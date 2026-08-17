Attribute VB_Name = "MD_Suspensiones"
'-------------------------------------------'
'Cargar encabezado de Suspensiones
'-------------------------------------------'
Sub EncSuspensiones()
Call BD_ConectarSuspensiones
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsC As Long, j As Long

Set rs = New ADODB.Recordset
SQL = "SELECT * FROM TB_Suspensiones"

rs.Open SQL, Cnn_Suspensiones, adOpenKeyset, adLockPessimistic
LsC = rs.Fields.Count

With BD_Suspensiones.Datos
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
    .ColumnHeaders("Cargo").Width = 150
    .ColumnHeaders("Dias").Width = 30
    .ColumnHeaders("Fecha_Inicial").Width = 70
    .ColumnHeaders("Fecha_Final").Width = 70
    .ColumnHeaders("Observacion").Width = 120
    .ColumnHeaders("Regional").Width = 60
    .ColumnHeaders("Empresa").Width = 60
    .ColumnHeaders("Nom_Novedad").Width = 65
    .ColumnHeaders("Tipo_Novedad").Width = 65
    .ColumnHeaders("Estado_Novedad").Width = 70
    .ColumnHeaders("Mes_Año").Width = 75
    .ColumnHeaders("Fecha_Modifica").Width = 100

End With

rs.Close
Set rs = Nothing
Cnn_Suspensiones.Close
End Sub

'-------------------------------------------'
'Cargar datos de Suspensiones
'-------------------------------------------'
Sub CargarSuspensiones()
Call BD_ConectarSuspensiones
Dim rs As ADODB.Recordset
Dim SQL As String
Dim LsR As Long, LsC As Long, j As Long
Dim itm As ListItem

Set rs = New Recordset
SQL = "SELECT * FROM TB_Suspensiones ORDER BY ID DESC"

rs.Open SQL, Cnn_Suspensiones, adOpenStatic, adLockReadOnly
If rs.EOF = True Then
    LsR = 0
Else
    rs.MoveLast
    LsR = rs.RecordCount
    rs.MoveFirst
End If

LsC = rs.Fields.Count
If LsR = 0 Then GoTo Final

With BD_Suspensiones.Datos
    .ListItems.Clear

    Do While Not rs.EOF
        Set itm = .ListItems.Add(Text:=Nz(rs.Fields(0).Value, ""))
        For j = 2 To LsC
            itm.ListSubItems.Add Text:=Nz(rs.Fields(j - 1).Value, "")
        Next j
        rs.MoveNext
    Loop

End With

BD_Suspensiones.Active_SQL = SQL
BD_Suspensiones.TotalReg.Caption = LsR
rs.Close
Set rs = Nothing

Exit Sub
Final:

BD_Suspensiones.Active_SQL = SQL
BD_Suspensiones.TotalReg.Caption = LsR
rs.Close
Cnn_Suspensiones.Close
Set rs = Nothing

End Sub

'-------------------------------------------'
'Registrar datos de Suspensiones
'-------------------------------------------'
Sub RegistroSuspensiones()
Call BD_ConectarSuspensiones
Call BD_ConectarEmpleados

Dim rs As ADODB.Recordset
Dim SQL, MesAño, buscar, Car, Emp, Region As String

Set rs = New Recordset
SQL = "SELECT * FROM TB_Suspensiones"
rs.Open SQL, Cnn_Suspensiones, adOpenKeyset, adLockPessimistic


With Registro_Suspensiones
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
    .Fields("Cedula") = Registro_Suspensiones.Cedula
    .Fields("Nombres") = Registro_Suspensiones.Nombre
    .Fields("Cargo") = Car
    .Fields("Dias") = Registro_Suspensiones.Dias
    .Fields("Fecha_Inicial") = CDate(Registro_Suspensiones.FechaIn)
    .Fields("Fecha_Final") = CDate(Registro_Suspensiones.FechaFn)
    .Fields("Observacion") = Registro_Suspensiones.Concepto
    .Fields("Regional") = Region
    .Fields("Empresa") = Emp
    .Fields("Tipo_Novedad") = "SUSPENSION"
    .Fields("Estado_Novedad") = "A"
    .Fields("Mes_Año") = MesAño
    .Fields("Fecha_Modifica") = Now
    
    Call Usuario_Activo
    .Fields("Usuario_Registro") = PublicVariants_UsuarioActivo
    .Fields("Usuario_Modifica") = PublicVariants_UsuarioActivo
    
    .Update
End With

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "NUEVO", "BD_Suspensiones", "Auditoria_Suspensiones", PublicVariants_CodigoUnico)
' --- Fin Auditoria Movimiento

Application.ScreenUpdating = True

MsgBox PublicVariants_CodigoUnico & " - Suspension registrada correctamente.", vbInformation, "Usuario"

rs.Close
Set rs = Nothing
Cnn_Suspensiones.Close
Unload Registro_Suspensiones
End Sub

'-------------------------------------------------------------'
'Cargar Listas desplegables Us BD_Suspensiones
'-------------------------------------------------------------'
Sub ListasSuspensiones()
Call BD_ConectarCatalogos
Dim rs As ADODB.Recordset
Dim SQL As String

Set rs = New Recordset

''' REGIONAL
SQL = "SELECT  Regional FROM TBcat_Regional ORDER BY Regional"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With BD_Suspensiones.Regional
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With

rs.Close

''' FILTRO POR
SQL = "SELECT  Filtro_Por FROM TBcat_FiltroPor ORDER BY Filtro_Por"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With BD_Suspensiones.FiltroPor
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

With BD_Suspensiones.Empresa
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
'Aplicar Filtro de Suspensiones
'---------------------------------------'
Sub FiltrarSuspensiones()
' --- Inicio_Verificar permisos --- '
    Call ParamPermiso("SUSPENSIONES", "CONSULTA")
    If Not ActivePerm.ActivoPermiso("FILTROS") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Final
    End If
' --- Final_Verificar permisos --- '

'--- Accion
Call BD_ConectarSuspensiones
Dim rs As ADODB.Recordset
Dim SQL As String, FtoCampo As String
Dim FeIn As Variant, FeFn As Variant
Dim filtros(0 To 1) As Variant
Dim FilCampos As Variant, FilValores As Variant

Set rs = New Recordset
SQL = BD_Suspensiones.Active_SQL.Value
Select Case BD_Suspensiones.FiltroPor.Value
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

With BD_Suspensiones
    FeIn = .FechaIn
    FeFn = .FechaFn
End With

rs.Open SQL, Cnn_Suspensiones, adOpenKeyset, adLockPessimistic

FilCampos = Array("Regional", "Empresa", FtoCampo)
With BD_Suspensiones
    FilValores = Array(.Regional, .Empresa, .NmTipoFiltro)
End With

Call FiltrarRecordsetEnListView(rs, BD_Suspensiones.Datos, FilCampos, FilValores, False, FeIn, FeFn, "Fecha_Inicial") '

rs.Close
Cnn_Suspensiones.Close
Set rs = Nothing

Final:
End Sub

'--------------------------------------------------'
'Cargar datos a la Us Detalle_Suspensiones
'--------------------------------------------------'
Sub CargarDatos_DetalleSuspensiones(ByRef cNvd As String)
' --- Inicio_Verificar permisos --- '
    Call ParamPermiso("SUSPENSIONES", "MODIFICACION", "BASICOS")
    If Not ActivePerm.ActivoPermiso("VISUALIZAR") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Final
    End If
' --- Final_Verificar permisos --- '

' --- Accion
Call BD_ConectarSuspensiones
Dim rs As ADODB.Recordset
Dim SQL As String, NvdCode As String

'--- Consulta para cargar los datos ---
Set rs = New ADODB.Recordset
SQL = "SELECT * FROM TB_Suspensiones WHERE Codigo_Novedad = " & cNvd

rs.Open SQL, Cnn_Suspensiones, adOpenStatic, adLockReadOnly

'--- Cargue de los datos ---
With rs
    ' Basicos
    Detalle_Suspensiones.Codigo = .Fields("Codigo_Novedad")
    Detalle_Suspensiones.Fecha = .Fields("Fecha_Registro")
    Detalle_Suspensiones.MesAño = .Fields("Mes_Año")
    Detalle_Suspensiones.Cedula = .Fields("Cedula")
    Detalle_Suspensiones.Nombre = .Fields("Nombres")
    Detalle_Suspensiones.Novedad = Nz(.Fields("Nom_Novedad"), "")
    Detalle_Suspensiones.TipNovedad = .Fields("Tipo_Novedad")
    Detalle_Suspensiones.Regional = .Fields("Regional")
    Detalle_Suspensiones.Empresa = .Fields("Empresa")
    Detalle_Suspensiones.Dias = .Fields("Dias")
    Detalle_Suspensiones.FechaIn = .Fields("Fecha_Inicial")
    Detalle_Suspensiones.FechaFn = .Fields("Fecha_Final")
    Detalle_Suspensiones.Cargo = .Fields("Cargo")
    Detalle_Suspensiones.Concepto = Nz(.Fields("Observacion"), "")
End With
Cnn_Suspensiones.Close
Set rs = Nothing
With Detalle_Suspensiones
    .Show
    .Top = (Application.Height / 2) - (.Height / 2)
    .Left = (Application.Width / 2) - (.Width / 2)
End With
Final:
End Sub

'-------------------------------------------'
'Modificar datos de Suspensiones
'-------------------------------------------'
Sub ModificarSuspensiones()
Call BD_ConectarSuspensiones
Dim rs As ADODB.Recordset
Dim SQL, CodNv, CodAse, Sl, MesAño As String

Set rs = New Recordset

CodNv = "'" & Detalle_Suspensiones.Codigo & "'"
SQL = "SELECT * FROM TB_Suspensiones" & " WHERE Codigo_Novedad = " & CodNv

rs.Open SQL, Cnn_Suspensiones, adOpenKeyset, adLockPessimistic

Application.ScreenUpdating = False

MesAño = UCase(Format(Detalle_Suspensiones.FechaIn, "MMMM")) & " / " & Year(Detalle_Suspensiones.FechaIn)

''' Modificar la base de datos
With rs
    .Fields("Nom_Novedad") = Detalle_Suspensiones.Novedad
    .Fields("Dias") = CDate(Detalle_Suspensiones.Dias)
    .Fields("Fecha_Inicial") = CDate(Detalle_Suspensiones.FechaIn)
    .Fields("Fecha_Final") = CDate(Detalle_Suspensiones.FechaFn)
    .Fields("Observacion") = Detalle_Suspensiones.Concepto
    .Fields("Mes_Año") = MesAño
    .Fields("Fecha_Modifica") = Now
    
    Call Usuario_Activo
    .Fields("Usuario_Modifica") = PublicVariants_UsuarioActivo
    
    .Update
End With

''' Modificar la Us Detalle_Suspensiones
With Detalle_Suspensiones
    .MesAño = MesAño
End With

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "MODIFICAR", "BD_Suspensiones", "Auditoria_Suspensiones", Detalle_Suspensiones.Codigo)
' --- Fin Auditoria Movimiento

Application.ScreenUpdating = True

MsgBox CodNv & " - Suspension modificada correctamente.", vbInformation, "Usuario"

rs.Close
Set rs = Nothing
Cnn_Suspensiones.Close
End Sub

'-------------------------------------------'
'Cancelar la modificacion de una Licencia
'-------------------------------------------'
Sub CancelarMod_Suspensiones()
Call BD_ConectarSuspensiones
Dim rs As ADODB.Recordset
Dim SQL, CodNv, CodAse, Sl As String

Set rs = New Recordset

CodNv = "'" & Detalle_Suspensiones.Codigo & "'"
SQL = "SELECT * FROM TB_Suspensiones" & " WHERE Codigo_Novedad = " & CodNv

rs.Open SQL, Cnn_Suspensiones, adOpenKeyset, adLockPessimistic

With Detalle_Suspensiones
    .Dias = rs.Fields("Dias")
    .FechaIn = rs.Fields("Fecha_Inicial")
    .FechaFn = rs.Fields("Fecha_Final")
    .Concepto = rs.Fields("Observacion")
    .MesAño = rs.Fields("Mes_Año")
    .Novedad = rs.Fields("Nom_Novedad")
End With

Cnn_Suspensiones.Close
rs.Close
Set rs = Nothing
End Sub

'-------------------------------------------'
'Eliminar Suspensiones
'-------------------------------------------'
Sub EliminarSuspensiones()
Call BD_ConectarSuspensiones
Dim rs As ADODB.Recordset
Dim SQL As String, CodNv As String

Set rs = New Recordset

CodNv = "'" & Detalle_Suspensiones.Codigo & "'"

' ---- Auditoria Movimiento
    Call Auditotia_Movimientos("BASE_DATOS", "ELIMINAR", "BD_Suspensiones", "Auditoria_Suspensiones", Detalle_Suspensiones.Codigo)
' --- Fin Auditoria Movimiento

Application.ScreenUpdating = False
''' Eliminar de la base de datos principal
SQL = "DELETE * FROM TB_Suspensiones WHERE Codigo_Novedad = " & CodNv
rs.Open SQL, Cnn_Suspensiones, adOpenKeyset, adLockPessimistic

Application.ScreenUpdating = True
MsgBox CodNv & " - Suspension Eliminada correctamente.", vbInformation, "Usuario"
Call FiltrarSuspensiones

Set rs = Nothing

End Sub


'--------------------------------------------
' Cargar el menu de los Suspensiones
'--------------------------------------------
Sub CargarMenu_Suspensiones()

With BD_Suspensiones.Menu.Nodes
    .Clear

    ''' Base de Datos
    .Add , , "BaseDatos", "Base de Datos", 7
        .Add "BaseDatos", tvwChild, "BD_Principal", "Base Principal", 7

    ''' Registro
    .Add , , "Registro", "Registro Suspensiones", 1
        .Add "Registro", tvwChild, "Reg_Nuevo", "Nuevo Registro", 2


    ''' Consulta
    .Add , , "Consulta", "Consulta Suspensiones", 4
        .Add "Consulta", tvwChild, "Con_Ftos", "Filtros", 8

    ''' Apariencia
    .Add , , "Apariencia", "Apariencia", 9
        .Add "Apariencia", tvwChild, "Ap_FullScream", "Full Scream", 9

End With

End Sub

'--------------------------------------------------------------------------
' Accionar las opcciones del menu de los Suspensiones
'--------------------------------------------------------------------------
Sub AccionarMenu_Suspensiones()

Dim SQL As String

With BD_Suspensiones.Menu
    Select Case .SelectedItem.Key

        ''' Base de Datos - Base Principal
        Case "BD_Principal"
            SQL = "SELECT * FROM TB_Suspensiones ORDER BY Id DESC"
            BD_Suspensiones.Active_SQL = SQL
            BD_Suspensiones.Titulo_Base.Caption = "Base de Datos " & vbCrLf & _
                                                                                                            "Suspensiones Principal"
            Call FiltrarSuspensiones
            BD_Suspensiones.TotalReg = PublicVariants_ContadorUniversal

        ''' Registro - Nuevo Registro
        Case "Reg_Nuevo"
            ' --- Inicio_Verificar permisos --- '
                Call ParamPermiso("SUSPENSIONES", "REGISTRO")
                If Not ActivePerm.ActivoPermiso("NUEVO REGISTRO") Then ' --- Permiso solicitado
                    MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
                    GoTo Final
                End If
            ' --- Final_Verificar permisos --- '
            PublicVariants_TipoRegistro = "Registrar"
            Registro_Suspensiones.Show

        ''' Consulta - Filtros
        Case "Con_Ftos"
            Select Case BD_Suspensiones.Paginas.Value
                Case 0
                    BD_Suspensiones.Paginas.Value = 1
                Case 1
                    BD_Suspensiones.Paginas.Value = 0
            End Select

' --- Pantalla Competa
        Case "Ap_FullScream"
'            Call FullScreen(BD_Suspensiones)
            
    End Select
End With
Final:
End Sub


