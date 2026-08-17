Attribute VB_Name = "MD_Licencias"

'-------------------------------------------'
'Cargar encabezado de Licencias
'-------------------------------------------'
Sub EncLicencias()
Call BD_ConectarLicencias
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsC As Long, j As Long

Set rs = New ADODB.Recordset
SQL = "SELECT * FROM TB_Licencias"

rs.Open SQL, Cnn_Licencias, adOpenKeyset, adLockPessimistic
LsC = rs.Fields.Count

With BD_Licencias.Datos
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
    .ColumnHeaders("Dias").Width = 30
    .ColumnHeaders("Fecha_Inicial").Width = 70
    .ColumnHeaders("Fecha_Final").Width = 70
    .ColumnHeaders("Tipo_Licencia").Width = 120
    .ColumnHeaders("Observacion").Width = 120
    .ColumnHeaders("Nom_Novedad").Width = 65
    .ColumnHeaders("Cargo").Width = 150
    .ColumnHeaders("Regional").Width = 60
    .ColumnHeaders("Empresa").Width = 60
    .ColumnHeaders("Tipo_Novedad").Width = 65
    .ColumnHeaders("Estado_Novedad").Width = 70
    .ColumnHeaders("Mes_Año").Width = 75
    .ColumnHeaders("Fecha_Modifica").Width = 100
    
End With

rs.Close
Set rs = Nothing
Cnn_Licencias.Close
End Sub

'-------------------------------------------'
'Cargar datos de Licencias
'-------------------------------------------'
Sub CargarLicencias()
Call BD_ConectarLicencias
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsR As Long, LsC As Long, j As Long
Dim itm As ListItem

Set rs = New Recordset
SQL = "SELECT * FROM TB_Licencias ORDER BY ID DESC"

rs.Open SQL, Cnn_Licencias, adOpenStatic, adLockReadOnly
If rs.EOF = True Then
    LsR = 0
Else
    rs.MoveLast
    LsR = rs.RecordCount
    rs.MoveFirst
End If

LsC = rs.Fields.Count
If LsR = 0 Then GoTo Final

With BD_Licencias.Datos
    .ListItems.Clear

    Do While Not rs.EOF
        Set itm = .ListItems.Add(Text:=Nz(rs.Fields(0).Value, ""))
        For j = 2 To LsC
            itm.ListSubItems.Add Text:=Nz(rs.Fields(j - 1).Value, "")
        Next j
        rs.MoveNext
    Loop

End With

BD_Licencias.Active_SQL = SQL
BD_Licencias.TotalReg.Caption = LsR
rs.Close
Set rs = Nothing

Exit Sub
Final:

BD_Licencias.Active_SQL = SQL
BD_Licencias.TotalReg.Caption = LsR
rs.Close
Cnn_Licencias.Close
Set rs = Nothing

End Sub

'-------------------------------------------'
'Registrar datos de Licencias
'-------------------------------------------'
Sub RegistroLicencias()
Call BD_ConectarLicencias
Call BD_ConectarEmpleados

Dim rs As ADODB.Recordset
Dim SQL, MesAño, buscar, Car, Emp, Region As String

Set rs = New Recordset
SQL = "SELECT * FROM TB_Licencias"
rs.Open SQL, Cnn_Licencias, adOpenKeyset, adLockPessimistic


With Registro_Licencias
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
    .Fields("Cedula") = Registro_Licencias.Cedula
    .Fields("Nombres") = Registro_Licencias.Nombre
    .Fields("Dias") = Registro_Licencias.Dias
    .Fields("Fecha_Inicial") = CDate(Registro_Licencias.FechaIn)
    .Fields("Fecha_Final") = CDate(Registro_Licencias.FechaFn)
    .Fields("Tipo_Licencia") = Registro_Licencias.TipLicencia
    .Fields("Observacion") = Registro_Licencias.Concepto
    .Fields("Cargo") = Car
    .Fields("Regional") = Region
    .Fields("Empresa") = Emp
    .Fields("Tipo_Novedad") = "LICENCIA"
    .Fields("Estado_Novedad") = "A"
    .Fields("Mes_Año") = MesAño
    .Fields("Fecha_Modifica") = Now
    
    Call Usuario_Activo
    .Fields("Usuario_Registro") = PublicVariants_UsuarioActivo
    .Fields("Usuario_Modifica") = PublicVariants_UsuarioActivo
    
    .Update
End With

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "NUEVO", "BD_Licencias", "Auditoria_Licencias", PublicVariants_CodigoUnico)
' --- Fin Auditoria Movimiento

Application.ScreenUpdating = True

MsgBox PublicVariants_CodigoUnico & " - Licencia registrada correctamente.", vbInformation, "Usuario"

rs.Close
Set rs = Nothing
Cnn_Licencias.Close
Unload Registro_Licencias
End Sub

'-------------------------------------------------------------'
'Cargar Listas desplegables Us BD_Licencias
'-------------------------------------------------------------'
Sub ListasLicencias()
Call BD_ConectarCatalogos
Dim rs As ADODB.Recordset
Dim SQL As String

Set rs = New Recordset

''' REGIONAL
SQL = "SELECT  Regional FROM TBcat_Regional ORDER BY Regional"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With BD_Licencias.Regional
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With

rs.Close

''' FILTRO POR
SQL = "SELECT  Filtro_Por FROM TBcat_FiltroPor ORDER BY Filtro_Por"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With BD_Licencias.FiltroPor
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

With BD_Licencias.Empresa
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
'Cargar Listas desplegables Us Registro_Licencias
'---------------------------------------------------------------'
Sub Listas_RegLicencias()
Call BD_ConectarCatalogos

Dim rs As ADODB.Recordset
Dim SQL As String

Set rs = New Recordset

''' Tipo de Licencia
SQL = "SELECT  Tipo_Licencia FROM TBcat_TipLicencia ORDER BY Tipo_Licencia ASC"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Registro_Licencias.TipLicencia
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
'Cargar Listas desplegables Us Detalle_Licencias
'---------------------------------------------------------------'

Sub Listas_DetalleLicencias()
Call BD_ConectarCatalogos

Dim rs As ADODB.Recordset
Dim SQL As String

Set rs = New Recordset

''' Tipo de Licencia
SQL = "SELECT  Tipo_Licencia FROM TBcat_TipLicencia ORDER BY Tipo_Licencia ASC"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With Detalle_Licencias.TipLicenciaMod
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
'Aplicar Filtro de Licencias
'---------------------------------------'
Sub FiltrarLicencias()
' --- Inicio_Verificar permisos --- '
    Call ParamPermiso("LICENCIAS", "CONSULTA")
    If Not ActivePerm.ActivoPermiso("FILTROS") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Final
    End If
' --- Final_Verificar permisos --- '

Call BD_ConectarLicencias
Dim rs As ADODB.Recordset
Dim SQL As String, FtoCampo As String
Dim FeIn As Variant, FeFn As Variant
Dim filtros(0 To 1) As Variant
Dim FilCampos As Variant, FilValores As Variant

Set rs = New Recordset
SQL = BD_Licencias.Active_SQL.Value
Select Case BD_Licencias.FiltroPor.Value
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

With BD_Licencias
    FeIn = .FechaIn
    FeFn = .FechaFn
End With

rs.Open SQL, Cnn_Licencias, adOpenKeyset, adLockPessimistic

FilCampos = Array("Regional", "Empresa", FtoCampo)
With BD_Licencias
    FilValores = Array(.Regional, .Empresa, .NmTipoFiltro)
End With

Call FiltrarRecordsetEnListView(rs, BD_Licencias.Datos, FilCampos, FilValores, False, FeIn, FeFn, "Fecha_Inicial") '

rs.Close
Cnn_Licencias.Close
Set rs = Nothing
Final:
End Sub

'--------------------------------------------------'
'Cargar datos a la Us Detalle_Licencias
'--------------------------------------------------'
Sub CargarDatos_DetalleLicencias(ByRef cNvd As String)
' --- Inicio_Verificar permisos --- '
    Call ParamPermiso("LICENCIAS", "MODIFICACION", "BASICOS")
    If Not ActivePerm.ActivoPermiso("VISUALIZAR") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Final
    End If
' --- Final_Verificar permisos --- '

' --- Accion
Call BD_ConectarLicencias
Dim rs As ADODB.Recordset
Dim SQL As String

'--- Consulta para cargar los datos ---
Set rs = New Recordset

SQL = "SELECT * FROM TB_Licencias WHERE Codigo_Novedad = " & cNvd

rs.Open SQL, Cnn_Licencias, adOpenStatic, adLockReadOnly

'--- Cargue de los datos ---
With rs
    ' Basicos
    Detalle_Licencias.Codigo = .Fields("Codigo_Novedad")
    Detalle_Licencias.Fecha = .Fields("Fecha_Registro")
    Detalle_Licencias.MesAño = .Fields("Mes_Año")
    Detalle_Licencias.Cedula = .Fields("Cedula")
    Detalle_Licencias.Nombre = .Fields("Nombres")
    Detalle_Licencias.Novedad = Nz(.Fields("Nom_Novedad"), "")
    Detalle_Licencias.TipNovedad = .Fields("Tipo_Novedad")
    Detalle_Licencias.Regional = .Fields("Regional")
    Detalle_Licencias.Empresa = .Fields("Empresa")
    Detalle_Licencias.Dias = .Fields("Dias")
    Detalle_Licencias.FechaIn = .Fields("Fecha_Inicial")
    Detalle_Licencias.FechaFn = .Fields("Fecha_Final")
    Detalle_Licencias.TipLicencia = .Fields("Tipo_Licencia")
    Detalle_Licencias.Cargo = .Fields("Cargo")
    Detalle_Licencias.Concepto = Nz(.Fields("Observacion"), "")
End With
'Cnn_Licencias.Close' --- Resulta que cuando se realiza el cargue sin mostrar la UserForm, esta ejecuta todo el código de Inicio,"
                                                                ' --- por lo que si este cierra la conexion con otra macro, aqui ya no hace falta cerrar la conexion
Set rs = Nothing
With Detalle_Licencias
    .Show
    .Top = (Application.Height / 2) - (.Height / 2)
    .Left = (Application.Width / 2) - (.Width / 2)
End With
Final:
End Sub


'-------------------------------------------'
'Modificar datos de Licencias
'-------------------------------------------'
Sub ModificarLicencias()
Call BD_ConectarLicencias
Dim rs As ADODB.Recordset
Dim SQL, CodNv, CodAse, Sl, MesAño As String

Set rs = New Recordset

CodNv = "'" & Detalle_Licencias.Codigo & "'"
SQL = "SELECT * FROM TB_Licencias" & " WHERE Codigo_Novedad = " & CodNv

rs.Open SQL, Cnn_Licencias, adOpenKeyset, adLockPessimistic

Application.ScreenUpdating = False

MesAño = UCase(Format(Detalle_Licencias.FechaIn, "MMMM")) & " / " & Year(Detalle_Licencias.FechaIn)

''' Modificar la base de datos
With rs
    .Fields("Nom_Novedad") = Detalle_Licencias.Novedad
    .Fields("Dias") = CDate(Detalle_Licencias.Dias)
    .Fields("Fecha_Inicial") = CDate(Detalle_Licencias.FechaIn)
    .Fields("Fecha_Final") = CDate(Detalle_Licencias.FechaFn)
    .Fields("Tipo_Licencia") = Detalle_Licencias.TipLicenciaMod
    .Fields("Observacion") = Detalle_Licencias.Concepto
    .Fields("Mes_Año") = MesAño
    .Fields("Fecha_Modifica") = Now
    
    Call Usuario_Activo
    .Fields("Usuario_Modifica") = PublicVariants_UsuarioActivo
    
    .Update
End With

''' Modificar la Us Detalle_Incapacidades
With Detalle_Licencias
    .TipLicencia = .TipLicenciaMod
    .MesAño = MesAño
End With

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "MODIFICAR", "BD_Licencias", "Auditoria_Licencias", Detalle_Licencias.Codigo)
' --- Fin Auditoria Movimiento

Application.ScreenUpdating = True

MsgBox CodNv & " - Licencia modificada correctamente.", vbInformation, "Usuario"

rs.Close
Set rs = Nothing
Cnn_Licencias.Close
End Sub

'-------------------------------------------'
'Cancelar la modificacion de una Licencia
'-------------------------------------------'
Sub CancelarMod_Licencias()
Call BD_ConectarLicencias
Dim rs As ADODB.Recordset
Dim SQL, CodNv, CodAse, Sl As String

Set rs = New Recordset

CodNv = "'" & Detalle_Licencias.Codigo & "'"
SQL = "SELECT * FROM TB_Licencias" & " WHERE Codigo_Novedad = " & CodNv

rs.Open SQL, Cnn_Licencias, adOpenKeyset, adLockPessimistic

With Detalle_Licencias
    .Dias = rs.Fields("Dias")
    .FechaIn = rs.Fields("Fecha_Inicial")
    .FechaFn = rs.Fields("Fecha_Final")
    .TipLicencia = rs.Fields("Tipo_Licencia")
    .Concepto = rs.Fields("Observacion")
    .MesAño = rs.Fields("Mes_Año")
    .Novedad = rs.Fields("Nom_Novedad")
End With

Cnn_Licencias.Close
rs.Close
Set rs = Nothing
End Sub

'-------------------------------------------'
'Eliminar Licencias
'-------------------------------------------'
Sub EliminarLicencias()
Call BD_ConectarLicencias
Dim rs As ADODB.Recordset
Dim SQL As String, CodNv As String

Set rs = New Recordset

CodNv = "'" & Detalle_Licencias.Codigo & "'"

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "ELIMINAR", "BD_Licencias", "Auditoria_Licencias", Detalle_Licencias.Codigo)
' --- Fin Auditoria Movimiento

Application.ScreenUpdating = False
''' Eliminar de la base de datos principal
SQL = "DELETE * FROM TB_Licencias WHERE Codigo_Novedad = " & CodNv
rs.Open SQL, Cnn_Licencias, adOpenKeyset, adLockPessimistic

Application.ScreenUpdating = True
MsgBox CodNv & " - Licencia Eliminada correctamente.", vbInformation, "Usuario"
Call FiltrarLicencias

Set rs = Nothing

End Sub

''-----------------------------------------------------------------------'
''Cargar encabezado de la liquidacion de Retiros
''-----------------------------------------------------------------------'
'Sub Enc_LiquidacionRetiros()
'Call BD_ConectarRetiros
'Dim Rs As ADODB.Recordset
'Dim Sql As String
'Dim LsC As Long, j As Long
'
'Set Rs = New ADODB.Recordset
'Sql = "SELECT * FROM TB_LiquidacionRetiros"
'
'Rs.Open Sql, Cnn_Retiros, adOpenKeyset, adLockPessimistic
'LsC = Rs.Fields.Count
'
'With Detalle_Retiros.Datos
'    .ColumnHeaders.Clear
'    .Gridlines = True
'    .FullRowSelect = True
'    .View = lvwReport
'    .LabelEdit = lvwManual
'
'If Rs.EOF Then GoTo FInal
'
'    For j = 0 To LsC - 1
'        .ColumnHeaders.Add , Rs.Fields(j).Name, Rs.Fields(j).Name, 0
'    Next j
'
'    .ColumnHeaders("Fecha_Registro").Width = 70
'    .ColumnHeaders("Nom_Liquidacion").Width = 80
'    .ColumnHeaders("Estado_Paz_Salvo").Width = 80
'    .ColumnHeaders("Estado_Pago").Width = 80
'    .ColumnHeaders("Estado_Retiro").Width = 80
'    .ColumnHeaders("Fecha_Actualiza").Width = 80
'    .ColumnHeaders("Usuario_Registro").Width = 70
'
'End With
'FInal:
'
'Rs.Close
'Set Rs = Nothing
'Cnn_Retiros.Close
'End Sub
'
''-----------------------------------------------------------------------'
''Cargar datos de la Afiliacion de Retiros
''-----------------------------------------------------------------------'
'Sub Cargar_LiquidacionRetiros()
'Call BD_ConectarRetiros
'Dim Rs As ADODB.Recordset
'Dim Sql As String, Cnv As String
'Dim LsR As Long, LsC As Long, j As Long
'Dim Itm As ListItem
'
'Set Rs = New Recordset
'Cnv = "'" & Detalle_Retiros.Codigo & "'"
'Sql = "SELECT * FROM TB_LiquidacionRetiros WHERE Codigo_Novedad = " & Cnv & " ORDER BY Id DESC"
'
'Rs.Open Sql, Cnn_Retiros, adOpenStatic, adLockReadOnly
'If Rs.EOF = True Then
'    LsR = 0
'Else
'    Rs.MoveLast
'    LsR = Rs.RecordCount
'    Rs.MoveFirst
'End If
'
'LsC = Rs.Fields.Count
'If LsR = 0 Then GoTo FInal
'
'With Detalle_Retiros.Datos
'    .ListItems.Clear
'
'    Do While Not Rs.EOF
'        Set Itm = .ListItems.Add(Text:=Nz(Rs.Fields(0).Value, ""))
'        For j = 2 To LsC
'            Itm.ListSubItems.Add Text:=Nz(Rs.Fields(j - 1).Value, "")
'        Next j
'        Rs.MoveNext
'    Loop
'
'End With
'
'FInal:
'
'Rs.Close
'Set Rs = Nothing
'Cnn_Retiros.Close
'
'End Sub
'
''-----------------------------------------------------------------------'
''Registrar datos de la liquidacion de Retiros
''-----------------------------------------------------------------------'
'Sub Registrar_LiquidacionRetiros()
'Call BD_ConectarRetiros
'Dim Rs As ADODB.Recordset
'Dim Sql As String, Cnv As String
'
'Set Rs = New Recordset
'Sql = "SELECT * FROM TB_LiquidacionRetiros"
'Rs.Open Sql, Cnn_Retiros, adOpenKeyset, adLockPessimistic
'
'With Rs
'    .AddNew
'    .Fields("Cedula") = Detalle_Retiros.Cedula
'    .Fields("Nombres") = Detalle_Retiros.Nombre
'    .Fields("Codigo_Novedad") = Detalle_Retiros.Codigo
'    .Fields("Fecha_Registro") = Date
'    .Fields("Nom_Liquidacion") = Detalle_Retiros.Liquidacion
'    .Fields("Estado_Paz_Salvo") = Detalle_Retiros.EstadoPz
'    .Fields("Estado_Pago") = Detalle_Retiros.EstadoPago
'    .Fields("Estado_Retiro") = Detalle_Retiros.Estado
'    .Fields("Fecha_Actualiza") = Detalle_Retiros.FechaActualiza
'    .Fields("Regional") = Detalle_Retiros.Regional
'    .Fields("Empresa") = Detalle_Retiros.Empresa
'    .Fields("Usuario_Registro") = "."
'    .Update
'End With
'
'Rs.Close
'
'Cnv = "'" & Detalle_Retiros.Codigo & "'"
'
'Sql = "SELECT * FROM TB_Retiros WHERE Codigo_Novedad = " & Cnv
'Rs.Open Sql, Cnn_Retiros, adOpenKeyset, adLockPessimistic
'
'With Rs
'    .Fields("Nom_Liquidacion") = Detalle_Retiros.Liquidacion
'    .Fields("Estado_Retiro") = Detalle_Retiros.Estado
'    .Fields("Fecha_Actualiza") = Detalle_Retiros.FechaActualiza
'    .Fields("Estado_Paz_Salvo") = Detalle_Retiros.EstadoPz
'    .Fields("Estado_Pago") = Detalle_Retiros.EstadoPago
'    .Fields("Fecha_Modifica") = Now
'    .Update
'End With
'
'Rs.Close
'Set Rs = Nothing
'Cnn_Retiros.Close
'MsgBox "El estado de liquidación fue actualizado correctamente", vbInformation, "Usuario"
'
'End Sub

'--------------------------------------------
' Cargar el menu de los Licencias
'--------------------------------------------
Sub CargarMenu_Licencias()

With BD_Licencias.Menu.Nodes
    .Clear

    ''' Base de Datos
    .Add , , "BaseDatos", "Base de Datos", 7
        .Add "BaseDatos", tvwChild, "BD_Principal", "Base Principal", 7

    ''' Registro
    .Add , , "Registro", "Registro Licencias", 1
        .Add "Registro", tvwChild, "Reg_Nuevo", "Nuevo Registro", 2


    ''' Consulta
    .Add , , "Consulta", "Consulta Licencias", 4
        .Add "Consulta", tvwChild, "Con_Ftos", "Filtros", 8

    ''' Apariencia
    .Add , , "Apariencia", "Apariencia", 9
        .Add "Apariencia", tvwChild, "Ap_FullScream", "Full Scream", 9

End With

End Sub

'--------------------------------------------------------------------------
' Accionar las opcciones del menu de los Licencias
'--------------------------------------------------------------------------
Sub AccionarMenu_Licencias()

Dim SQL As String

With BD_Licencias.Menu
    Select Case .SelectedItem.Key

        ''' Base de Datos - Base Principal
        Case "BD_Principal"
            SQL = "SELECT * FROM TB_Licencias ORDER BY Id DESC"
            BD_Licencias.Active_SQL = SQL
            BD_Licencias.Titulo_Base.Caption = "Base de Datos " & vbCrLf & _
                                                                                                            "Licencias Principal"
            Call FiltrarLicencias
            BD_Licencias.TotalReg = PublicVariants_ContadorUniversal

        ''' Registro - Nuevo Registro
        Case "Reg_Nuevo"
            ' --- Inicio_Verificar permisos --- '
                Call ParamPermiso("LICENCIAS", "REGISTRO")
                If Not ActivePerm.ActivoPermiso("NUEVO REGISTRO") Then ' --- Permiso solicitado
                    MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
                    GoTo Final
                End If
            ' --- Final_Verificar permisos --- '
            PublicVariants_TipoRegistro = "Registrar"
            Registro_Licencias.Show

        ''' Consulta - Filtros
        Case "Con_Ftos"
            Select Case BD_Licencias.Paginas.Value
                Case 0
                    BD_Licencias.Paginas.Value = 1
                Case 1
                    BD_Licencias.Paginas.Value = 0
            End Select

       
       ' --- Pantalla Competa
        Case "Ap_FullScream"
'            Call FullScreen(BD_Licencias)
            
    End Select
End With
Final:
End Sub
