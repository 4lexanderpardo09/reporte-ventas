Attribute VB_Name = "MD_Consolidado"
'-------------------------------------------'
'Cargar encabezado de Consolidado
'-------------------------------------------'
Sub EncConsolidado()
Call Campos_Consolidado
Dim LsC As Long, j As Long

With BD_Consolidado.Datos
    .ColumnHeaders.Clear
    .Gridlines = True
    .FullRowSelect = True
    .View = lvwReport
    .LabelEdit = lvwManual
    
    LsC = RsFinal.Fields.Count

    For j = 0 To LsC - 1
        .ColumnHeaders.Add , RsFinal.Fields(j).Name, RsFinal.Fields(j).Name, 100
    Next j

    .ColumnHeaders("Codigo_Novedad").Width = 80
    .ColumnHeaders("Fecha_Registro").Width = 65
    .ColumnHeaders("Cedula").Width = 70
    .ColumnHeaders("Nombres").Width = 180
    .ColumnHeaders("Tipo_Novedad").Width = 65
    .ColumnHeaders("Dias").Width = 35
    .ColumnHeaders("Fecha_Inicial").Width = 65
    .ColumnHeaders("Fecha_Final").Width = 65
    
     .ColumnHeaders("Nom_Novedad").Width = 60
      .ColumnHeaders("Nom_Nomina").Width = 60
    
    .ColumnHeaders("Cargo").Width = 150
    .ColumnHeaders("Regional").Width = 60
    .ColumnHeaders("Empresa").Width = 60
    .ColumnHeaders("Observacion").Width = 120
    .ColumnHeaders("Estado_Novedad").Width = 70
    .ColumnHeaders("Mes_Año").Width = 75
    .ColumnHeaders("Fecha_Modifica").Width = 100
    
End With

RsFinal.Close
Set RsFinal = Nothing

End Sub

Sub CargarConsolidado()

Dim itm As ListItem
Dim i, j, LsR As Long

Call Consolidar_Novedades

' --- Cargar en el ListView ---
With BD_Consolidado.Datos
.ListItems.Clear

    RsFinal.MoveFirst
    Do While Not RsFinal.EOF
        Set itm = .ListItems.Add(Text:=Nz(RsFinal.Fields(0), ""))
        For j = 2 To RsFinal.Fields.Count
            itm.ListSubItems.Add Text:=Nz(RsFinal.Fields(j - 1), "")
        Next j
        RsFinal.MoveNext
    Loop
End With

RsFinal.Close
Set RsFinal = Nothing
End Sub


Sub AgregarDatos(nombreTabla As String, TipoNovedad As String, RsFinal As ADODB.Recordset)
    Dim rs As ADODB.Recordset
    Dim SQL As String
    Dim Cnn As ADODB.Connection
    
    Select Case nombreTabla
    Case "TB_incapacidades"
    Call BD_ConectarIncapacidades
    Cnn = Cnn_Incapacidades
    
    Case "TB_ingresos"
    Call BD_ConectarIngresos
    Cnn = Cnn_Ingresos
    
    Case "TB_Licencias"
    Call BD_ConectarLicencias
    Cnn = Cnn_Licencias
    
    Case "TB_retiros"
    Call BD_ConectarRetiros
    Cnn = Cnn_Retiros
    
    Case "TB_suspensiones"
    Call BD_ConectarSuspensiones
    Cnn = Cnn_Suspensiones
    
    Case "TB_vacaciones"
    Call BD_ConectarVacaciones
    Cnn = Cnn_Vacaciones
    
End Select

    SQL = "SELECT Codigo_Novedad, Fecha_Registro, Cedula, Nombres, Cargo, Regional, Empresa, Observación, Estado_Novedad, Mes_Año, Fecha_Modifica FROM " & nombreTabla
    
    Set rs = New ADODB.Recordset
    rs.Open SQL, Cnn, adOpenStatic, adLockReadOnly
    
    Do While Not rs.EOF
        RsFinal.AddNew
        RsFinal.Fields("Codigo_Novedad").Value = rs!Codigo_Novedad
        RsFinal.Fields("Fecha_Registro").Value = rs!Fecha_Registro
        RsFinal.Fields("Cedula").Value = rs!Cedula
        RsFinal.Fields("Nombres").Value = rs!Nombres
        RsFinal.Fields("Tipo_Novedad").Value = TipoNovedad
        RsFinal.Fields("Cargo").Value = rs!Cargo
        RsFinal.Fields("Regional").Value = rs!Regional
        RsFinal.Fields("Empresa").Value = rs!Empresa
        RsFinal.Fields("Observación").Value = rs!Observación
        RsFinal.Fields("Estado_Novedad").Value = rs!Estado_Novedad
        RsFinal.Fields("Mes_Año").Value = rs!Mes_Año
        RsFinal.Fields("Fecha_Modifica").Value = rs!Fecha_Modifica
        RsFinal.Update
        rs.MoveNext
    Loop
    
    rs.Close
    Set rs = Nothing
End Sub

'-------------------------------------------------------------'
'Cargar Listas desplegables Us BD_Consolidado
'-------------------------------------------------------------'
Sub ListasConsolidado()
Call BD_ConectarCatalogos
Dim rs As ADODB.Recordset
Dim SQL As String

Set rs = New Recordset

''' REGIONAL
SQL = "SELECT  Regional FROM TBcat_Regional ORDER BY Regional"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With BD_Consolidado.Regional
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With

rs.Close

''' FILTRO POR
SQL = "SELECT  Filtro_Por FROM TBcat_FiltroPor ORDER BY Filtro_Por"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With BD_Consolidado.FiltroPor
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

With BD_Consolidado.Empresa
    Do While Not rs.EOF
        If Not IsNull(rs.Fields(0).Value) Then .AddItem rs.Fields(0).Value
        rs.MoveNext
    Loop
End With
rs.Close

''' TIPO DE NOVEDAD
SQL = "SELECT  Tipo_Novedad FROM TBcat_TipNovedad ORDER BY Tipo_Novedad"
rs.Open SQL, Cnn_Catalogos, adOpenStatic, adLockReadOnly

With BD_Consolidado.TipoNovedad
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
'Aplicar Filtro de Consolidado
'---------------------------------------'
Sub FiltrarConsolidado()
' --- Inicio_Verificar permisos --- '
    Call ParamPermiso("CONSOLIDADO", "CONSULTA")
    If Not ActivePerm.ActivoPermiso("FILTROS") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Final
    End If
' --- Final_Verificar permisos --- '
Dim FtoCampo As String
Dim FeIn As Variant, FeFn As Variant
Dim filtros(0 To 1) As Variant
Dim FilCampos As Variant, FilValores As Variant
Dim SQL As String, Exc As String

SQL = BD_Consolidado.Active_SQL.Value
Exc = BD_Consolidado.BDExclude.Value

Select Case BD_Consolidado.FiltroPor.Value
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

With BD_Consolidado
    FeIn = .FechaIn
    FeFn = .FechaFn
End With

Call Consolidar_Novedades(BD_Consolidado.Active_SQL, Exc)

FilCampos = Array("Regional", "Empresa", "Tipo_Novedad", FtoCampo)
With BD_Consolidado
    FilValores = Array(.Regional, .Empresa, .TipoNovedad, .NmTipoFiltro)
End With

Call FiltrarRecordsetEnListView(RsFinal, BD_Consolidado.Datos, FilCampos, FilValores, False, FeIn, FeFn, "Fecha_Inicial")

RsFinal.Close
Set RsFinal = Nothing
Final:
End Sub



'---------------------------------------
' Abrir el detalle de las novedades'
'--------------------------------------'
Sub AbrirDetalle_Novedad(ByRef TipoNovedad As String, cNovedad As String)
Select Case TipoNovedad
    Case "INCAPACIDAD"
        Call CargarDatos_DetalleIncapacidades(cNovedad)
    Case "INGRESO"
        Call CargarDatos_DetalleIngresos(cNovedad)
    Case "LICENCIA"
        Call CargarDatos_DetalleLicencias(cNovedad)
    Case "RETIRO"
        Call CargarDatos_DetalleRetiros(cNovedad)
    Case "SUSPENSION"
        Call CargarDatos_DetalleSuspensiones(cNovedad)
    Case "VACACIONES"
        Call CargarDatos_DetalleVacaciones(cNovedad)
End Select
End Sub
Sub CargarMenu_Consolidado()

With BD_Consolidado.Menu.Nodes
    .Clear

    ''' Base de Datos
    .Add , , "BaseDatos", "Base de Datos", 7
        .Add "BaseDatos", tvwChild, "BD_Principal", "Base Principal", 7

    ''' Registro
    .Add , , "Registro", "Registro Consolidado", 1
        .Add "Registro", tvwChild, "Reg_Inc", "Reg. Incapacidad", 11
        .Add "Registro", tvwChild, "Reg_Ing", "Reg. Ingreso", 12
        .Add "Registro", tvwChild, "Reg_Lic", "Reg. Licencia", 13
        .Add "Registro", tvwChild, "Reg_Ret", "Reg. Retiro", 14
        .Add "Registro", tvwChild, "Reg_Sus", "Reg. Suspension", 15
        .Add "Registro", tvwChild, "Reg_Vac", "Reg. Vacaciones", 16

    ''' Consulta
    .Add , , "Consulta", "Consulta Consolidado", 4
        .Add "Consulta", tvwChild, "Con_sNvd", "Nov. sin registro", 5

    ''' Apariencia
    .Add , , "Apariencia", "Apariencia", 9
        .Add "Apariencia", tvwChild, "Ap_FullScream", "Full Scream", 9

End With

End Sub
'--------------------------------------------------------------------------
' Accionar las opcciones del menu de los Consolidado
'--------------------------------------------------------------------------
Sub AccionarMenu_Consolidado()

Dim SQL As String

With BD_Consolidado.Menu
    Select Case .SelectedItem.Key

        ''' Base de Datos - Base Principal
        Case "BD_Principal"
            BD_Consolidado.Active_SQL = Clear
            BD_Consolidado.BDExclude = Clear
            BD_Consolidado.Titulo_Base.Caption = "Base de Datos " & vbCrLf & _
                                                                                                            "Consolidado Principal"
            Call FiltrarConsolidado
            BD_Consolidado.TotalReg = PublicVariants_ContadorUniversal
            
        ''' Registro - Nuevo Registro
        Case "Reg_Inc" ' --- Incapacidades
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
        Case "Reg_Ing" ' --- Ingresos
            ' --- Inicio_Verificar permisos --- '
                Call ParamPermiso("INGRESOS", "REGISTRO")
                If Not ActivePerm.ActivoPermiso("NUEVO REGISTRO") Then ' --- Permiso solicitado
                    MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
                    GoTo Final
                End If
            ' --- Final_Verificar permisos --- '
            
            ' --- Accion
            Registro_Ingresos.Show
        Case "Reg_Lic" ' --- Ingresos
            ' --- Inicio_Verificar permisos --- '
                Call ParamPermiso("LICENCIAS", "REGISTRO")
                If Not ActivePerm.ActivoPermiso("NUEVO REGISTRO") Then ' --- Permiso solicitado
                    MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
                    GoTo Final
                End If
            ' --- Final_Verificar permisos --- '
            
            ' --- Accion
            Registro_Licencias.Show
        Case "Reg_Ret" ' --- Retiros
            ' --- Inicio_Verificar permisos --- '
                Call ParamPermiso("RETIROS", "REGISTRO")
                If Not ActivePerm.ActivoPermiso("NUEVO REGISTRO") Then ' --- Permiso solicitado
                    MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
                    GoTo Final
                End If
            ' --- Final_Verificar permisos --- '
            
            ' --- Accion
            Registro_Retiros.Show
        Case "Reg_Sus" ' --- Suspensiones
            ' --- Inicio_Verificar permisos --- '
                Call ParamPermiso("SUSPENSIONES", "REGISTRO")
                If Not ActivePerm.ActivoPermiso("NUEVO REGISTRO") Then ' --- Permiso solicitado
                    MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
                    GoTo Final
                End If
            ' --- Final_Verificar permisos --- '
            
            ' --- Accion
            Registro_Suspensiones.Show
        Case "Reg_Vac" ' --- Ingresos
            ' --- Inicio_Verificar permisos --- '
                Call ParamPermiso("VACACIONES", "REGISTRO")
                If Not ActivePerm.ActivoPermiso("NUEVO REGISTRO") Then ' --- Permiso solicitado
                    MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
                    GoTo Final
                End If
            ' --- Final_Verificar permisos --- '
            
            ' --- Accion
            Registro_Vacaciones.Show

'            PublicVariants_TipoRegistro = "Registrar"
        Case "Con_sNvd"
            BD_Consolidado.BDExclude = "TB_Vacaciones"
            BD_Consolidado.Active_SQL = " WHERE TRIM(Nom_Novedad) = '' OR Nom_Novedad IS NULL "
            BD_Consolidado.Titulo_Base.Caption = "Base de Datos " & vbCrLf & _
                                                                                                            "Novedades sin Registrar"
            Call FiltrarConsolidado
            BD_Consolidado.TotalReg.Caption = PublicVariants_ContadorUniversal
            If PublicVariants_ContadorUniversal = 0 Then BD_Consolidado.Datos.ListItems.Clear
            
  ' --- Pantalla Competa
        Case "Ap_FullScream"
'            Call FullScreen(BD_Consolidado)
            
    End Select
End With
Final:
End Sub

