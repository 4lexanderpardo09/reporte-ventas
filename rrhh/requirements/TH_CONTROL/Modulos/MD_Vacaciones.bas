Attribute VB_Name = "MD_Vacaciones"
'-------------------------------------------'
'Cargar encabezado de Vacaciones
'-------------------------------------------'
Sub EncVacaciones()
Call BD_ConectarVacaciones
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsC As Long, j As Long

Set rs = New ADODB.Recordset
SQL = "SELECT * FROM TB_Vacaciones"

rs.Open SQL, Cnn_Vacaciones, adOpenKeyset, adLockPessimistic
LsC = rs.Fields.Count

With BD_Vacaciones.Datos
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
    .ColumnHeaders("Fecha_Inicial").Width = 70
    .ColumnHeaders("Dias_Disfrutar").Width = 50
    .ColumnHeaders("Dias_Compensar").Width = 50
    .ColumnHeaders("Fecha_Final").Width = 70
    .ColumnHeaders("Periodo").Width = 130
    .ColumnHeaders("Observacion").Width = 100
    .ColumnHeaders("Estado_Vacaciones").Width = 70
    .ColumnHeaders("Nom_Nomina").Width = 60
    .ColumnHeaders("Regional").Width = 60
    .ColumnHeaders("Cargo").Width = 120
    .ColumnHeaders("Empresa").Width = 60
    .ColumnHeaders("Tipo_Novedad").Width = 70
    .ColumnHeaders("Estado_Novedad").Width = 45
    .ColumnHeaders("Mes_Año").Width = 70
    
End With

rs.Close
Set rs = Nothing
Cnn_Vacaciones.Close
End Sub

'-------------------------------------------'
'Cargar datos de Vacaciones
'-------------------------------------------'
Sub CargarVacaciones()
Call BD_ConectarVacaciones
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsR As Long, LsC As Long, j As Long
Dim itm As ListItem

Set rs = New Recordset
SQL = "SELECT * FROM TB_Vacaciones ORDER BY ID DESC"

rs.Open SQL, Cnn_Vacaciones, adOpenStatic, adLockReadOnly
If rs.EOF = True Then
    LsR = 0
Else
    rs.MoveLast
    LsR = rs.RecordCount
    rs.MoveFirst
End If

LsC = rs.Fields.Count
If LsR = 0 Then GoTo Final

With BD_Vacaciones.Datos
    .ListItems.Clear

    Do While Not rs.EOF
        Set itm = .ListItems.Add(Text:=Nz(rs.Fields(0).Value, ""))
        For j = 2 To LsC
            itm.ListSubItems.Add Text:=Nz(rs.Fields(j - 1).Value, "")
        Next j
        rs.MoveNext
    Loop

End With

BD_Vacaciones.Active_SQL = SQL
BD_Vacaciones.TotalReg.Caption = LsR
rs.Close
Set rs = Nothing

Exit Sub
Final:

BD_Vacaciones.Active_SQL = SQL
BD_Vacaciones.TotalReg.Caption = LsR
rs.Close
Cnn_Vacaciones.Close
Set rs = Nothing

End Sub

'-------------------------------------------'
'Registrar datos de Vacaciones
'-------------------------------------------'
Sub RegistroVacaciones()
Call BD_ConectarVacaciones
Call BD_ConectarEmpleados

Dim rs As ADODB.Recordset
Dim SQL, MesAño, buscar, Car, Emp, Region As String

Set rs = New Recordset
SQL = "SELECT * FROM TB_Vacaciones"

rs.Open SQL, Cnn_Vacaciones, adOpenKeyset, adLockPessimistic


With Registro_Vacaciones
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
    .Fields("Cedula") = Registro_Vacaciones.Cedula
    .Fields("Nombres") = Registro_Vacaciones.Nombre
    .Fields("Fecha_Inicial") = CDate(Registro_Vacaciones.FechaIn)
    .Fields("Dias_Disfrutar") = Registro_Vacaciones.DiasIn
    .Fields("Dias_Compensar") = Registro_Vacaciones.DiasFn
    .Fields("Fecha_Final") = CDate(Registro_Vacaciones.FechaFn)
    .Fields("Periodo") = Registro_Vacaciones.Periodo
    .Fields("Observacion") = Registro_Vacaciones.Concepto
    .Fields("Estado_Vacaciones") = "PENDIENTE"
    .Fields("Regional") = Region
    .Fields("Cargo") = Car
    .Fields("Empresa") = Emp
    .Fields("Tipo_Novedad") = "VACACIONES"
    .Fields("Estado_Novedad") = "A"
    .Fields("Mes_Año") = MesAño
    .Fields("Fecha_Modifica") = Now
    
    Call Usuario_Activo
    .Fields("Usuario_Registro") = PublicVariants_UsuarioActivo
    .Fields("Usuario_Modifica") = PublicVariants_UsuarioActivo
    
    .Update
End With

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "NUEVO", "BD_Vacaciones", "Auditoria_Vacaciones", PublicVariants_CodigoUnico)
' --- Fin Auditoria Movimiento

Application.ScreenUpdating = True

MsgBox PublicVariants_CodigoUnico & " - Vacaiones registradas correctamente.", vbInformation, "Usuario"

rs.Close
Set rs = Nothing
Cnn_Vacaciones.Close
Unload Registro_Vacaciones
End Sub

'-------------------------------------------------------------'
'Cargar Listas desplegables Us BD_Vacaciones
'-------------------------------------------------------------'
Sub ListasVacaciones()
Call BD_ConectarCatalogos
Dim rs As ADODB.Recordset
Dim SQL As String

Set rs = New Recordset

''' REGIONAL
SQL = "SELECT  Regional FROM TBcat_Regional ORDER BY Regional"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With BD_Vacaciones.Regional
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With

rs.Close

''' FILTRO POR
SQL = "SELECT  Filtro_Por FROM TBcat_FiltroPor ORDER BY Filtro_Por"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With BD_Vacaciones.FiltroPor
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

With BD_Vacaciones.Empresa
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
'Cargar Listas desplegables Us Detalle_Vacaciones
'---------------------------------------------------------------'

Sub Listas_DetalleVacaciones()
Call BD_ConectarCatalogos

Dim rs As ADODB.Recordset
Dim SQL As String

Set rs = New Recordset

''' Tipo de Retiro
SQL = "SELECT  Estado_Vacaciones FROM TBcat_EstadoVacaciones ORDER BY Estado_Vacaciones ASC"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Detalle_Vacaciones.Estado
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
'Aplicar Filtro de Vacaciones
'---------------------------------------'
Sub FiltrarVacaciones()
' --- Inicio_Verificar permisos --- '
    Call ParamPermiso("VACACIONES", "CONSULTA")
    If Not ActivePerm.ActivoPermiso("FILTROS") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Final
    End If
' --- Final_Verificar permisos --- '
Call BD_ConectarVacaciones
Dim rs As ADODB.Recordset
Dim SQL As String, FtoCampo As String
Dim FeIn As Variant, FeFn As Variant
Dim filtros(0 To 1) As Variant
Dim FilCampos As Variant, FilValores As Variant

Set rs = New Recordset
SQL = BD_Vacaciones.Active_SQL.Value
Select Case BD_Vacaciones.FiltroPor.Value
    Case "CEDULA"
        FtoCampo = "Cedula"
    Case "CODIGO"
        FtoCampo = "Codigo_Novedad"
    Case "NOMBRES"
        FtoCampo = "Nombres"
    Case "NOVEDAD"
        FtoCampo = "Nom_Nomina"
    Case "CARGO"
        FtoCampo = "Cargo"
End Select

With BD_Vacaciones
    FeIn = .FechaIn
    FeFn = .FechaFn
End With

rs.Open SQL, Cnn_Vacaciones, adOpenKeyset, adLockPessimistic

FilCampos = Array("Regional", "Empresa", FtoCampo)
With BD_Vacaciones
    FilValores = Array(.Regional, .Empresa, .NmTipoFiltro)
End With

Call FiltrarRecordsetEnListView(rs, BD_Vacaciones.Datos, FilCampos, FilValores, False, FeIn, FeFn, "Fecha_Inicial") '

rs.Close
Cnn_Vacaciones.Close
Set rs = Nothing
Final:
End Sub

'--------------------------------------------------'
'Cargar datos a la Us Detalle_Vacaciones
'--------------------------------------------------'
Sub CargarDatos_DetalleVacaciones(ByRef cNvd As String)
' --- Inicio_Verificar permisos --- '
    Call ParamPermiso("VACACIONES", "MODIFICACION", "BASICOS")
    If Not ActivePerm.ActivoPermiso("VISUALIZAR") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Final
    End If
' --- Final_Verificar permisos --- '

' --- Accion
Call BD_ConectarVacaciones
Dim rs As ADODB.Recordset
Dim SQL As String

'--- Consulta para cargar los datos ---
Set rs = New Recordset
SQL = "SELECT * FROM TB_Vacaciones WHERE Codigo_Novedad = " & cNvd

rs.Open SQL, Cnn_Vacaciones, adOpenStatic, adLockReadOnly

'--- Cargue de los datos ---
With rs
    ' Basicos
    Detalle_Vacaciones.Codigo = .Fields("Codigo_Novedad")
    Detalle_Vacaciones.Fecha = .Fields("Fecha_Registro")
    Detalle_Vacaciones.MesAño = .Fields("Mes_Año")
    Detalle_Vacaciones.Cedula = .Fields("Cedula")
    Detalle_Vacaciones.Nombre = .Fields("Nombres")
    Detalle_Vacaciones.TipNovedad = .Fields("Tipo_Novedad")
    Detalle_Vacaciones.FechaIn = .Fields("Fecha_Inicial")
    Detalle_Vacaciones.DiasIn = .Fields("Dias_Disfrutar")
    Detalle_Vacaciones.DiasFn = .Fields("Dias_Compensar")
    Detalle_Vacaciones.FechaFn = .Fields("Fecha_Final")
    Detalle_Vacaciones.Regional = .Fields("Regional")
    Detalle_Vacaciones.Empresa = .Fields("Empresa")
    Detalle_Vacaciones.Cargo = .Fields("Cargo")
    Detalle_Vacaciones.Periodo = .Fields("Periodo")
    Detalle_Vacaciones.Concepto = Nz(.Fields("Observacion"), "")

    ' Liquidacion
    Detalle_Vacaciones.Novedad = Nz(.Fields("Nom_Nomina"), "")
    Detalle_Vacaciones.Estado = .Fields("Estado_Vacaciones")
End With

'Cnn_Vacaciones.Close ' --- Resulta que cuando se realiza el cargue sin mostrar la UserForm, esta ejecuta todo el código de Inicio,"
                                                                ' --- por lo que si este cierra la conexion con otra macro, aqui ya no hace falta cerrar la conexion

Call CargarDatos_DocVacaciones(cNvd, "'VACACIONES'")
Call Enc_LiquidacionVacaciones
Call Cargar_LiquidacionVacaciones(cNvd)

With Detalle_Vacaciones
    Call CargarIconosDesdeRuta(.icoList, RedImageBase("IC_Empleados") & "\", 25, 25, ".jpg")
    .docData.SmallIcons = .icoList
    LoadDocNovedades rs.Fields("Codigo_Novedad"), rs.Fields("Cedula"), .docData, True
    .Show
    .Top = (Application.Height / 2) - (.Height / 2)
    .Left = (Application.Width / 2) - (.Width / 2)
End With

Set rs = Nothing
Final:
End Sub


'-------------------------------------------'
'Modificar datos de Vacaciones
'-------------------------------------------'
Sub ModificarVacaciones()
Call BD_ConectarVacaciones
Dim rs As ADODB.Recordset
Dim SQL, CodNv, CodAse, Sl, MesAño As String

Set rs = New Recordset

CodNv = "'" & Detalle_Vacaciones.Codigo & "'"
SQL = "SELECT * FROM TB_Vacaciones" & " WHERE Codigo_Novedad = " & CodNv

rs.Open SQL, Cnn_Vacaciones, adOpenKeyset, adLockPessimistic

Application.ScreenUpdating = False

MesAño = UCase(Format(Detalle_Vacaciones.FechaIn, "MMMM")) & " / " & Year(Detalle_Vacaciones.FechaIn)

''' Modificar la base de datos
With rs
    .Fields("Fecha_Inicial") = CDate(Detalle_Vacaciones.FechaIn)
    .Fields("Dias_Disfrutar") = Detalle_Vacaciones.DiasIn
    .Fields("Dias_Compensar") = Detalle_Vacaciones.DiasFn
    .Fields("Fecha_Final") = CDate(Detalle_Vacaciones.FechaFn)
    .Fields("Periodo") = Detalle_Vacaciones.Periodo
    .Fields("Observacion") = Detalle_Vacaciones.Concepto
    .Fields("Mes_Año") = MesAño
    .Fields("Fecha_Modifica") = Now
    
    Call Usuario_Activo
    .Fields("Usuario_Modifica") = PublicVariants_UsuarioActivo
    
    .Update
End With

''' Modificar la Us Detalle_Vacaciones
With Detalle_Vacaciones
    .MesAño = MesAño
End With

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "MODIFICAR", "BD_Vacaciones", "Auditoria_Vacaciones", Detalle_Vacaciones.Codigo)
' --- Fin Auditoria Movimiento

Application.ScreenUpdating = True

MsgBox CodNv & " - Vacaciones modificadas correctamente.", vbInformation, "Usuario"

rs.Close
Set rs = Nothing
Cnn_Vacaciones.Close
End Sub

'------------------------------------------------------'
'Cancelar la modificacion de unas vacaciones
'------------------------------------------------------'
Sub CancelarMod_Vacaciones()
Call BD_ConectarVacaciones
Dim rs As ADODB.Recordset
Dim SQL, CodNv, CodAse, Sl As String

Set rs = New Recordset

CodNv = "'" & Detalle_Vacaciones.Codigo & "'"
SQL = "SELECT * FROM TB_Vacaciones" & " WHERE Codigo_Novedad = " & CodNv

rs.Open SQL, Cnn_Vacaciones, adOpenKeyset, adLockPessimistic

With Detalle_Vacaciones

    .FechaIn = rs.Fields("Fecha_Inicial")
    .DiasIn = rs.Fields("Dias_Disfrutar")
    .DiasFn = rs.Fields("Dias_Compensar")
    .FechaFn = rs.Fields("Fecha_Final")
    .Periodo = rs.Fields("Periodo")
    .Concepto = rs.Fields("Observacion")
    .MesAño = rs.Fields("Mes_Año")

End With

Cnn_Vacaciones.Close
rs.Close
Set rs = Nothing
End Sub

'-------------------------------------------'
'Eliminar Vacaciones
'-------------------------------------------'
Sub EliminarVacaciones()
Call BD_ConectarVacaciones
Dim rs As ADODB.Recordset
Dim SQL As String, CodNv As String

Set rs = New Recordset

CodNv = "'" & Detalle_Vacaciones.Codigo & "'"

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "ELIMINAR", "BD_Vacaciones", "Auditoria_Vacaciones", Detalle_Vacaciones.Codigo)
' --- Fin Auditoria Movimiento

Application.ScreenUpdating = False
''' Eliminar de la base de datos principal
SQL = "DELETE * FROM TB_Vacaciones WHERE Codigo_Novedad = " & CodNv
rs.Open SQL, Cnn_Vacaciones, adOpenKeyset, adLockPessimistic

''' Eliminar de la base de Liquidacion de Vacaciones
SQL = "DELETE * FROM TB_LiqVacaciones WHERE Codigo_Novedad = " & CodNv
rs.Open SQL, Cnn_Vacaciones, adOpenKeyset, adLockPessimistic

Application.ScreenUpdating = True
MsgBox CodNv & " - Retiro Eliminado correctamente.", vbInformation, "Usuario"
Call FiltrarVacaciones

Set rs = Nothing

End Sub

'-----------------------------------------------------------------------'
'Cargar encabezado de la liquidacion de Vacaciones
'-----------------------------------------------------------------------'
Sub Enc_LiquidacionVacaciones()
Call BD_ConectarVacaciones
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsC As Long, j As Long

Set rs = New ADODB.Recordset
SQL = "SELECT * FROM TB_LiqVacaciones"

rs.Open SQL, Cnn_Vacaciones, adOpenKeyset, adLockPessimistic
LsC = rs.Fields.Count

With Detalle_Vacaciones.Datos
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
    .ColumnHeaders("Detalle").Width = 80
    .ColumnHeaders("Fecha_Actualiza").Width = 80
    .ColumnHeaders("Estado_Vacaciones").Width = 80
    .ColumnHeaders("Nom_Nomina").Width = 80

End With
Final:

rs.Close
Set rs = Nothing
Cnn_Vacaciones.Close
End Sub

'-----------------------------------------------------------------------'
'Cargar datos de la Afiliacion de Vacaciones
'-----------------------------------------------------------------------'
Sub Cargar_LiquidacionVacaciones(ByRef cNvd As String)
Call BD_ConectarVacaciones
Dim rs As ADODB.Recordset
Dim SQL As String, Cnv As String
Dim LsR As Long, LsC As Long, j As Long
Dim itm As ListItem

Set rs = New Recordset
SQL = "SELECT * FROM TB_LiqVacaciones WHERE Codigo_Novedad = " & cNvd & " ORDER BY Id DESC"

rs.Open SQL, Cnn_Vacaciones, adOpenStatic, adLockReadOnly
If rs.EOF = True Then
    LsR = 0
Else
    rs.MoveLast
    LsR = rs.RecordCount
    rs.MoveFirst
End If

LsC = rs.Fields.Count
If LsR = 0 Then GoTo Final

With Detalle_Vacaciones.Datos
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
Cnn_Vacaciones.Close

End Sub

'-----------------------------------------------------------------------'
'Registrar datos de la liquidacion de Vacaciones
'-----------------------------------------------------------------------'
Sub Registrar_LiquidacionVacaciones()
Call BD_ConectarVacaciones
Dim rs As ADODB.Recordset
Dim SQL As String, Cnv As String

Set rs = New Recordset
SQL = "SELECT * FROM TB_LiqVacaciones"
rs.Open SQL, Cnn_Vacaciones, adOpenKeyset, adLockPessimistic



'--- Base de datos - liquidacion de vacaciones
With rs
    .AddNew
    .Fields("Cedula") = Detalle_Vacaciones.Cedula
    .Fields("Nombres") = Detalle_Vacaciones.Nombre
    .Fields("Codigo_Novedad") = Detalle_Vacaciones.Codigo
    .Fields("Fecha_Registro") = Date
    .Fields("Estado_Vacaciones") = Detalle_Vacaciones.Estado
    .Fields("Nom_Nomina") = Detalle_Vacaciones.Novedad
    .Fields("Fecha_Actualiza") = Detalle_Vacaciones.FechaActualizar
    .Fields("Detalle") = Detalle_Vacaciones.Detalle
    .Fields("Regional") = Detalle_Vacaciones.Regional
    .Fields("Empresa") = Detalle_Vacaciones.Empresa
    
    Call Usuario_Activo
    .Fields("Usuario_Registro") = PublicVariants_UsuarioActivo
    
    .Update
End With

rs.Close

Cnv = "'" & Detalle_Vacaciones.Codigo & "'"

SQL = "SELECT * FROM TB_Vacaciones WHERE Codigo_Novedad = " & Cnv
rs.Open SQL, Cnn_Vacaciones, adOpenKeyset, adLockPessimistic


' --- Base de datos vacaciones
With rs
    .Fields("Nom_Nomina") = Detalle_Vacaciones.Novedad
    .Fields("Estado_Vacaciones") = Detalle_Vacaciones.Estado
    .Fields("Fecha_Modifica") = Now
    
    Call Usuario_Activo
    .Fields("Usuario_Modifica") = PublicVariants_UsuarioActivo
    
    .Update
End With

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "MODIFICAR", "BD_Vacaciones", "Auditoria_Vacaciones", Detalle_Vacaciones.Codigo)
' --- Fin Auditoria Movimiento

rs.Close
Set rs = Nothing
Cnn_Vacaciones.Close
MsgBox "El estado de liquidación fue actualizado correctamente", vbInformation, "Usuario"

End Sub

'--------------------------------------------
' Cargar el menu de los Vacaciones
'--------------------------------------------
Sub CargarMenu_Vacaciones()

With BD_Vacaciones.Menu.Nodes
    .Clear

    ''' Base de Datos
    .Add , , "BaseDatos", "Base de Datos", 7
        .Add "BaseDatos", tvwChild, "BD_Principal", "Base Principal", 7

    ''' Registro
    .Add , , "Registro", "Registro Vacaciones", 1
        .Add "Registro", tvwChild, "Reg_Nuevo", "Nuevo Registro", 2


    ''' Consulta
    .Add , , "Consulta", "Consulta Vacaciones", 4
        .Add "Consulta", tvwChild, "Con_Ftos", "Filtros", 8
        .Add "Consulta", tvwChild, "Con_SinProg", "Vac. sin Programar", 5
        .Add "Consulta", tvwChild, "Con_SinLq", "Vac. sin Liquidar", 5

    ''' Apariencia
    .Add , , "Apariencia", "Apariencia", 9
        .Add "Apariencia", tvwChild, "Ap_FullScream", "Full Scream", 9

End With

End Sub

'--------------------------------------------------------------------------
' Accionar las opcciones del menu de los Vacaciones
'--------------------------------------------------------------------------
Sub AccionarMenu_Vacaciones()

Dim SQL As String

With BD_Vacaciones.Menu
    Select Case .SelectedItem.Key

        ''' Base de Datos - Base Principal
        Case "BD_Principal"
            SQL = "SELECT * FROM TB_Vacaciones ORDER BY Id DESC"
            BD_Vacaciones.Active_SQL = SQL
            BD_Vacaciones.Titulo_Base.Caption = "Base de Datos " & vbCrLf & _
                                                                                                            "Vacaciones Principal"
            Call FiltrarVacaciones
            BD_Vacaciones.TotalReg = PublicVariants_ContadorUniversal

        ''' Registro - Nuevo Registro
        Case "Reg_Nuevo"
            ' --- Inicio_Verificar permisos --- '
                Call ParamPermiso("VACACIONES", "REGISTRO")
                If Not ActivePerm.ActivoPermiso("NUEVO REGISTRO") Then ' --- Permiso solicitado
                    MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
                    GoTo Final
                End If
            ' --- Final_Verificar permisos --- '
            PublicVariants_TipoRegistro = "Registrar"
            Registro_Vacaciones.Show

        ''' Consulta - Filtros
        Case "Con_Ftos"
            Select Case BD_Vacaciones.Paginas.Value
                Case 0
                    BD_Vacaciones.Paginas.Value = 1
                Case 1
                    BD_Vacaciones.Paginas.Value = 0
            End Select

        ''' Consulta - Vacaciones sin programar
        Case "Con_SinProg"
            ' --- Inicio_Verificar permisos --- '
                Call ParamPermiso("VACACIONES", "CONSULTA", "SQL")
                If Not ActivePerm.ActivoPermiso("VAC. SIN PROGRAMAR") Then ' --- Permiso solicitado
                    MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
                    GoTo Final
                End If
            ' --- Final_Verificar permisos --- '
            SQL = "SELECT * FROM TB_Vacaciones WHERE Estado_Vacaciones = 'PENDIENTE' ORDER BY Id DESC"
            BD_Vacaciones.Active_SQL = SQL
            BD_Vacaciones.Titulo_Base.Caption = "Base de Datos " & vbCrLf & _
                                                                                                            "Vacaciones Sin Programar"
            Call FiltrarVacaciones
            If PublicVariants_ContadorUniversal = 0 Then BD_Vacaciones.Datos.ListItems.Clear
            BD_Vacaciones.TotalReg = PublicVariants_ContadorUniversal

        Case "Con_SinLq"
            ' --- Inicio_Verificar permisos --- '
                Call ParamPermiso("VACACIONES", "CONSULTA", "SQL")
                If Not ActivePerm.ActivoPermiso("VAC. SIN LIQUIDAR") Then ' --- Permiso solicitado
                    MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
                    GoTo Final
                End If
            ' --- Final_Verificar permisos --- '
            SQL = "SELECT * FROM TB_Vacaciones WHERE Estado_Vacaciones = 'PROGRAMADO' ORDER BY Id DESC"
            BD_Vacaciones.Active_SQL = SQL
            BD_Vacaciones.Titulo_Base.Caption = "Base de Datos " & vbCrLf & _
                                                                                                            "Vacaciones Sin Liquidar"
            Call FiltrarVacaciones
            If PublicVariants_ContadorUniversal = 0 Then BD_Vacaciones.Datos.ListItems.Clear
            BD_Vacaciones.TotalReg = PublicVariants_ContadorUniversal
            

  ' --- Pantalla Competa
        Case "Ap_FullScream"
'            Call FullScreen(BD_Vacaciones)
    End Select
End With
Final:
End Sub

'-------------------------------------------------------------------------------'
'--- TODO EL CÓDIGO PARA LA DOCUMENTACIÓN DE LAS VACACIONES ---
'-------------------------------------------------------------------------------'

'-----------------------------------
' Abrir Documentacion
'-----------------------------------
Sub AbrirDoc_Vacaciones()
' --- Inicio_Verificar permisos --- '
    Call ParamPermiso("VACACIONES", "DOCUMENTACION")
    If Not ActivePerm.ActivoPermiso("ABRIR DOCUMENTO") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Final
    End If
' --- Final_Verificar permisos --- '

' --- Accion
    Dim ruta As String
    Dim Dtxt As MSForms.TextBox
    Set Dtxt = Detalle_Vacaciones.Frm_Datos.controls("ID_" & PublicVariants_Condicional)
        If Not Dtxt <> "" Then
            GoTo Final
        End If
    ruta = Detalle_Vacaciones.Frm_Datos.controls("RD_" & PublicVariants_Condicional)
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
'Cargar datos Documentación de Vacaciones
'-----------------------------------------------------------------------'
Sub CargarDatos_DocVacaciones(ByRef cNvd As String, ByRef tNvd As String)
    Call BD_ConectarVacaciones
    Call BD_ConectarCatalogos
    Dim rs As Recordset, rs2 As Recordset
    Dim SQL, Slq2, CodNv, TipNv, CDoc As String
    Dim Dtxt As MSForms.TextBox
    Dim FinalData As Long
    
    FinalData = 3
    
    Set rs = New ADODB.Recordset
    Set rs2 = New ADODB.Recordset
    TipNv = "'" & Detalle_Vacaciones.TipNovedad & "'"
    CodNv = "'" & Detalle_Vacaciones.Codigo & "'"
    SQL = "SELECT Categoria_Documento FROM TBcat_CategoriaDocumentos WHERE Tipo_Novedad = " & tNvd
    rs.Open SQL, Cnn_Catalogos, adOpenKeyset, adLockPessimistic
    With Detalle_Vacaciones
        For i = 1 To FinalData
            Set Dtxt = .controls("CD_" & i)
                Dtxt = rs.Fields(0)
                CDoc = "'" & rs.Fields(0) & "'"
            On Error Resume Next
                Sql2 = "SELECT Id, Fecha_Cargue, Ruta_Documento FROM DOC_Vacaciones WHERE Codigo_Novedad = " & cNvd & _
                " AND Categoria_Documento = " & CDoc
                rs2.Open Sql2, Cnn_Vacaciones, adOpenKeyset, adLockPessimistic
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
    Cnn_Vacaciones.Close
    Cnn_Catalogos.Close
End Sub

'-----------------------------------'
'Eliminar Documentos Vacaciones
'-----------------------------------'
Sub EliminarDoc_Vacaciones()
' --- Inicio_Verificar permisos --- '
    Call ParamPermiso("VACACIONES", "DOCUMENTACION")
    If Not ActivePerm.ActivoPermiso("ELIMINAR DOCUMENTO") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Final
    End If
' --- Final_Verificar permisos --- '

' --- Accion
    Call BD_ConectarVacaciones
    Dim rs As ADODB.Recordset
    Dim SQL As String
    Dim i As Long
    Dim Dtxt As MSForms.TextBox
    Dim ruta As String
    Dim Respuesta As VbMsgBoxResult
    Dim strID As String
    
    '--- Codigo par elimnar el documento
        
        Set Dtxt = Detalle_Vacaciones.Frm_Datos.controls("ID_" & PublicVariants_Condicional)
        
        If Not Dtxt <> "" Then
            GoTo Final
        End If

        ruta = Detalle_Vacaciones.Frm_Datos.controls("RD_" & PublicVariants_Condicional)
        strID = Detalle_Vacaciones.Frm_Datos.controls("ID_" & PublicVariants_Condicional)
        
        If Dir(ruta) = "" Then
            MsgBox "El archivo no existe: " & ruta, vbCritical
            GoTo Final
        End If
    
        ' Confirmación antes de eliminar
        Respuesta = MsgBox("¿Está seguro que desea eliminar el documento?" & vbCrLf & ruta, vbYesNo + vbQuestion, "Usuario")
        If Respuesta = vbYes Then
            On Error Resume Next
            ' ---- Auditoria Movimiento
                Call Auditotia_Movimientos("'GESTION_DOCUMENTAL'", "'ELIMINAR'", Cnn_Vacaciones, "Auditoria_Vacaciones", Detalle_Vacaciones.Codigo)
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
        SQL = "DELETE * FROM DOC_Vacaciones WHERE Id = " & strID
        rs.Open SQL, Cnn_Vacaciones, adOpenKeyset, adLockPessimistic
        Set rs = Nothing
    
        With Detalle_Vacaciones
            Set Dtxt = .Frm_Datos.controls("ID_" & PublicVariants_Condicional)
                Dtxt = Clear
            Set Dtxt = .Frm_Datos.controls("FC_" & PublicVariants_Condicional)
                Dtxt = Clear
            Set Dtxt = .Frm_Datos.controls("RD_" & PublicVariants_Condicional)
                Dtxt = Clear
        End With
        
Final:
    On Error Resume Next
        Cnn_Vacaciones.Close
        Set Dtxt = Nothing
    On Error GoTo 0
End Sub
'-----------------------------------------------------------------------'
'Registrar datos Documentación de Vacaciones
'-----------------------------------------------------------------------'
Sub RegistroDatos_DocVacaciones()
' --- Inicio_Verificar permisos --- '
    Call ParamPermiso("VACACIONES", "DOCUMENTACION")
    If Not ActivePerm.ActivoPermiso("NUEVO DOCUMENTO") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Final
    End If
' --- Final_Verificar permisos --- '

' --- Accion
    Call BD_ConectarVacaciones
    Call BD_RutasAcceso
    Call Usuario_Activo
    Dim rs As Recordset
    Dim SQL, CodNv, TipNv As String
    Dim Root, rta As String
    Dim FilePath, NuevaCarpeta, rutaFinal, Codigo, CDoc As String
    Dim fd As FileDialog
   Dim Dtxt As MSForms.TextBox
   
   Set Dtxt = Detalle_Vacaciones.Frm_Datos.controls("ID_" & PublicVariants_Condicional)

    If Dtxt <> "" Then
        MsgBox "Lo siento, ya exite un documento cargado.", vbExclamation, "Usuario"
        GoTo Final
   End If
   
    Set rs = New ADODB.Recordset
    SQL = "SELECT * FROM DOC_Vacaciones"
    rs.Open SQL, Cnn_Vacaciones, adOpenKeyset, adLockPessimistic
    
    rta = Funcion_Look("'VACACIONES'", Cnn_Rutas, "Tipo_Novedad", "Ruta_Conexion", "TB_RutasDocumentacion")
    Root = PublicVariants_RedConection & rta
    
    ' --- Código que te hace elegir el documento y lo guarda en la carpeta
        
        ' --- Código dinámico (puedes adaptarlo a una celda, variable o textbox del formulario)
        CDoc = Detalle_Vacaciones.Frm_Datos.controls("CD_" & PublicVariants_Condicional) ' --- CD = Categoria_Documento
        CodNv = Detalle_Vacaciones.Codigo
        Codigo = CDoc & "_" & CodNv '--- Codigo = DOC_RETIRO_VAC_00223
        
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
                .Fields("Codigo_Novedad") = Detalle_Vacaciones.Codigo
                .Fields("Fecha_Cargue") = Now
                .Fields("Tipo_Novedad") = Detalle_Vacaciones.TipNovedad
                .Fields("Categoria_Documento") = CDoc
                .Fields("Codigo_Documento") = Codigo
                .Fields("Ruta_Documento") = rutaFinal
                
                .Fields("Usuario_Cargue") = PublicVariants_UsuarioActivo
            .Update
        End With
        
        ' ---- Auditoria Movimiento
            Call Auditotia_Movimientos("'GESTION_DOCUMENTAL'", "'NUEVO'", Cnn_Vacaciones, "Auditoria_Vacaciones", Detalle_Vacaciones.Codigo)
        ' --- Fin Auditoria Movimiento
        
        MsgBox "Documento registrado con exito.", vbInformation, "Usuario"
        rs.Close
        Set rs = Nothing
    
Final:
    On Error Resume Next
        PublicVariants_Condicional = Empty
        Cnn_Vacaciones.Close
        Set Dtxt = Nothing
    On Error GoTo 0
End Sub
