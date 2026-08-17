Attribute VB_Name = "Btn_Excel"
Sub BtnExcel_Login()
    Login.Show vbModal = False
End Sub
'----------------------------------------------------------'
' --- ACCESO A TODO LOS MODULOS DEL INICIO --- '
'----------------------------------------------------------'
Sub BtnExcel_AbrirBDIncapacidades()
    ' --- Inicio_Verificar permisos --- '
        Call ParamPermiso("INCAPACIDADES")
        If Not ActivePerm.ActivoPermiso("VISUALIZAR") Then ' --- Permiso solicitado
            MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
            GoTo Final
        End If
    ' --- Final_Verificar permisos --- '
    
    ' --- Realizar Accion ---'
        BD_Incapacidades.Show
Final:
End Sub
Sub BtnExcel_AbrirBDIngresos()
    ' --- Inicio_Verificar permisos --- '
        Call ParamPermiso("INGRESOS")
        If Not ActivePerm.ActivoPermiso("VISUALIZAR") Then ' --- Permiso solicitado
            MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
            GoTo Final
        End If
    ' --- Final_Verificar permisos --- '
    
    ' --- Realizar Accion ---'
        BD_Ingresos.Show
Final:
End Sub
Sub BtnExcel_AbrirBDRetiros()
    ' --- Inicio_Verificar permisos --- '
        Call ParamPermiso("RETIROS")
        If Not ActivePerm.ActivoPermiso("VISUALIZAR") Then ' --- Permiso solicitado
            MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
            GoTo Final
        End If
    ' --- Final_Verificar permisos --- '
    
    ' --- Realizar Accion ---'
        BD_Retiros.Show
Final:
End Sub
Sub BtnExcel_AbrirBDVacaciones()
    ' --- Inicio_Verificar permisos --- '
        Call ParamPermiso("VACACIONES")
        If Not ActivePerm.ActivoPermiso("VISUALIZAR") Then ' --- Permiso solicitado
            MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
            GoTo Final
        End If
    ' --- Final_Verificar permisos --- '
    
    ' --- Realizar Accion ---'
        BD_Vacaciones.Show
Final:
End Sub
Sub BtnExcel_AbrirBDLicencias()
    ' --- Inicio_Verificar permisos --- '
        Call ParamPermiso("LICENCIAS")
        If Not ActivePerm.ActivoPermiso("VISUALIZAR") Then ' --- Permiso solicitado
            MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
            GoTo Final
        End If
    ' --- Final_Verificar permisos --- '
    
    ' --- Realizar Accion ---'
        BD_Licencias.Show
Final:
End Sub
Sub BtnExcel_AbrirBDSuspensiones()
    ' --- Inicio_Verificar permisos --- '
        Call ParamPermiso("SUSPENSIONES")
        If Not ActivePerm.ActivoPermiso("VISUALIZAR") Then ' --- Permiso solicitado
            MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
            GoTo Final
        End If
    ' --- Final_Verificar permisos --- '
    
    ' --- Realizar Accion ---'
        BD_Suspensiones.Show
Final:
End Sub
Sub BtnExcel_AbrirBDConsolidado()
    ' --- Inicio_Verificar permisos --- '
        Call ParamPermiso("CONSOLIDADO")
        If Not ActivePerm.ActivoPermiso("VISUALIZAR") Then ' --- Permiso solicitado
            MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
            GoTo Final
        End If
    ' --- Final_Verificar permisos --- '
    
    ' --- Realizar Accion ---'
        BD_Consolidado.Show
Final:
End Sub

'---- EMPLEADOS ----

Sub BtnExcel_AbrirFichaEmpleados()
    FichaEmpleado.Show vbModal = False
End Sub
Sub BtnExcel_AbrirRegistroEmpleados()
    Registro_Empleados.Show vbModal = False
End Sub

'----------------------------------------------------------'
' --- ACCESO A TODO LOS MODULOS DEL INICIO --- '
'----------------------------------------------------------'

Sub BtnExcel_AbrirRaiz()
    Raiz.Show
End Sub
Sub BtnExcel_AbrirReportes()
    MsgBox "Inhabilitato temporalmente.", vbInformation, "Usuario"
End Sub


' ---Otros Botones de Excel
Sub BtnExcel_HojasOpcion()
    With US_Opciones.Datos
        .ColumnHeaders.Clear
        .ListItems.Clear

        .Gridlines = True
        .View = lvwReport
        .ColumnHeaders.Add , , "Opciones", 144
        .ListItems.Add Text:="Mostrar Hojas"
        .ListItems.Add Text:="Ocultar Hojas"
        .ListItems.Add Text:="Ocultar Ribbon"
        .ListItems.Add Text:="Mostrar Ribbon"

    End With
    US_Opciones.Show
End Sub
Sub BtnExcel_UsuarioOpcion()
    With US_Opciones.Datos
        .ColumnHeaders.Clear
        .ListItems.Clear
        
        .Gridlines = True
        .View = lvwReport
        .ColumnHeaders.Add , , "Opciones", 144
        .ListItems.Add Text:="Cambiar Usuario"
    End With
    US_Opciones.Show
End Sub
