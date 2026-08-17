Attribute VB_Name = "Personalizacion"
'------------------------------------------------'
'Personalizar la Us Registro_Incapacidades
'------------------------------------------------'
Sub Personalizar_RegistroIncapacidades()
Dim ColorBase As Variant
Dim ColorShadow As Variant
Dim ColorEncabezado As Variant
Dim colorBorde As Variant
ColorBase = VBA.RGB(235, 235, 235) 'Color de La userform
ColorShadow = VBA.RGB(224, 224, 224) 'Color para la barra tipo sombra
ColorEncabezado = VBA.RGB(29, 93, 35) 'Color para los encabezados
colorBorde = VBA.RGB(217, 217, 217) 'Color para los bordes

With Registro_Incapacidades
    .BackColor = ColorBase
    .TxtCedula.BackColor = ColorEncabezado
    .TxtConcepto.BackColor = ColorEncabezado
    .TxtDiagnostico.BackColor = ColorEncabezado
    .TxtDias.BackColor = ColorEncabezado
    .TxtFechaFin.BackColor = ColorEncabezado
    .TxtFechaInicia.BackColor = ColorEncabezado
    .TxtNombre.BackColor = ColorEncabezado
    .TxtTipInca.BackColor = ColorEncabezado
    .TxtNmDiagnostico.BackColor = ColorEncabezado
    .Shadow1.BackColor = ColorShadow
    .Shadow2.BackColor = ColorShadow
    .Shadow3.BackColor = ColorShadow
    .Sw4.BackColor = ColorShadow

End With
End Sub

'------------------------------------------------'
'Personalizar la Us BD_Incapacidades
'------------------------------------------------'
Sub Personailzar_BDIncapacidades()
Dim ColorEncabezado As Variant, ColorLb As Variant, ColorMenu As Variant, ColorFont  As Variant, ColorFontBtn As Variant, ColorBc1 As Variant
Dim ColorBarMenu, Colorbg As Variant, ColorBgTxt As Variant
ColorEncabezado = VBA.RGB(45, 70, 97) 'Color para los encabezados
ColorBarMenu = VBA.RGB(45, 70, 97) ' Color barrita de menu
Colorbg = RGB(45, 50, 80) ' Color del Back Ground
ColorLb = RGB(66, 70, 105) ' --- Color de las LB del filtro
ColorFont = RGB(192, 202, 210) ' --- Color de fuente
ColorFontBtn = RGB(66, 70, 105) ' --- Color de fuente para botones
ColorBc1 = VBA.RGB(249, 212, 185)

With BD_Incapacidades

    ' --- ListView
    .Datos.BackColor = ColorFont
'    .Datos.ForeColor = ColorFont
    
    '.BackColor = ColorBg
    .MenuBar.BackColor = ColorLb
    .Paginas.BackColor = Colorbg

    .Titulo_Base.ForeColor = ColorFont
    .Titulo_TotalReg.ForeColor = ColorFont
    .TotalReg.ForeColor = ColorFont
    
    ' --- Tipo Filtro
    .LB_FiltroPor.BackColor = ColorLb
    .TxtFiltroPor.ForeColor = ColorFont
    .FiltroPor.ForeColor = ColorFont
    .LB_DropDown1.ForeColor = ColorFont
    .FiltroPor.BackColor = ColorLb
    
    '--- Nombre Tipo Filtro
    .LB_NmTipoFiltro.BackColor = ColorLb
    .TxtNmTipoFiltro.ForeColor = ColorFont
    .NmTipoFiltro.ForeColor = ColorFont
    
    '--- Fecha Inicial
    .LB_FechaIn.BackColor = ColorLb
    .TxtFechaIn.ForeColor = ColorFont
    .FechaIn.ForeColor = ColorFont
    
    '--- Fecha Final
    .LB_FechaFn.BackColor = ColorLb
    .TxtFechaFn.ForeColor = ColorFont
    .FechaFn.ForeColor = ColorFont
    
    '--- Regional
    .LB_Regional.BackColor = ColorLb
    .TxtRegional.ForeColor = ColorFont
    .Regional.ForeColor = ColorFont
    .LB_DropDown2.ForeColor = ColorFont
    .Regional.BackColor = ColorLb
    
    '---Empresa
    .LB_Empresa.BackColor = ColorLb
    .TxtEmpresa.ForeColor = ColorFont
    .Empresa.ForeColor = ColorFont
    .LB_DropDown3.ForeColor = ColorFont
    .Empresa.BackColor = ColorLb
    
    '---TipoIncapacidad
    .LB_TipoIncapacidad.BackColor = ColorLb
    .TxtTipoIncapacidad.ForeColor = ColorFont
    .TipoIncapacidad.ForeColor = ColorFont
    .LB_DropDown4.ForeColor = ColorFont
    .TipoIncapacidad.BackColor = ColorLb
    
    '--- Botones
    .LB_BtnFiltrar.ForeColor = ColorFontBtn
    .LB_BtnFiltrar.BorderColor = ColorBc1
    
    .LB_BtnVaciar.ForeColor = ColorFontBtn
    .LB_BtnVaciar.BorderColor = ColorBc1
    
    .LB_BtnReporte.ForeColor = ColorFontBtn
    .LB_BtnReporte.BorderColor = ColorBc1
 
    ' --- Sp
    .Sp1.BackColor = ColorLb
    .Sp2.BackColor = ColorLb
End With

End Sub

'------------------------------------------------'
'Agregar Iconos a  la Us BD_Incapacidades
'------------------------------------------------'
Sub Iconos_Incapacidades()

Call BD_RutasAcceso
    Dim Root, rta As String
    rta = Funcion_Look("'IC_Incapacidades'", Cnn_Rutas, "Image_List", "Ruta_Conexion", "TB_RutasImageList")
    Root = PublicVariants_RedConection & rta
    
Dim Cod, ruta, Png, CRp As String
Dim i, CantIc, CantRp As Long

Cod = "\ICINC_"
CRp = "\RPINC_"
CantIc = 9
CantRp = 1
Png = ".JPG"

With BD_Incapacidades
    .Iconos.ImageWidth = 26
    .Iconos.ImageHeight = 26
    '.IC_Report.ImageWidth = 26
    '.IC_Report.ImageHeight = 26
End With

With BD_Incapacidades.Iconos.ListImages
    .Clear
    For i = 1 To CantIc
        ruta = Root & Cod & i & Png
        .Add , Cod & i, LoadPicture(ruta)
    Next i
End With
'With BD_Incapacidades.IC_Report.ListImages
'    .Clear
'    For i = 1 To CantRp
'        Ruta = Rta_Iconos & CRp & i & Png
'        .Add , Cod & i, LoadPicture(Ruta)
'    Next i
'End With

Set BD_Incapacidades.Menu.ImageList = BD_Incapacidades.Iconos
'Set BD_Incapacidades.Datos.ImageList = BD_Incapacidades.IC_Report

End Sub

'--------------------------------
' Ingresos - Personalizacion
'--------------------------------

'------------------------------------------------'
'Personalizar la Us BD_Ingresos
'------------------------------------------------'
Sub Personailzar_BDIngresos()
Dim ColorEncabezado As Variant, ColorLb As Variant, ColorMenu As Variant, ColorFont  As Variant, ColorFontBtn As Variant, ColorBc1 As Variant
Dim ColorBarMenu, Colorbg As Variant, ColorBgTxt As Variant
ColorEncabezado = VBA.RGB(45, 70, 97) 'Color para los encabezados
ColorBarMenu = VBA.RGB(45, 70, 97) ' Color barrita de menu
Colorbg = RGB(45, 50, 80) ' Color del Back Ground
ColorLb = RGB(66, 70, 105) ' --- Color de las LB del filtro
ColorFont = RGB(192, 202, 210) ' --- Color de fuente
ColorFontBtn = RGB(66, 70, 105) ' --- Color de fuente para botones
ColorBc1 = VBA.RGB(249, 212, 185)

With BD_Ingresos

    ' --- ListView
    .Datos.BackColor = ColorFont
'    .Datos.ForeColor = ColorFont
    
    '.BackColor = ColorBg
    .MenuBar.BackColor = ColorLb
    .Paginas.BackColor = Colorbg

    .Titulo_Base.ForeColor = ColorFont
    .Titulo_TotalReg.ForeColor = ColorFont
    .TotalReg.ForeColor = ColorFont
    
    ' --- Tipo Filtro
    .LB_FiltroPor.BackColor = ColorLb
    .TxtFiltroPor.ForeColor = ColorFont
    .FiltroPor.ForeColor = ColorFont
    .LB_DropDown1.ForeColor = ColorFont
    .FiltroPor.BackColor = ColorLb
    
    '--- Nombre Tipo Filtro
    .LB_NmTipoFiltro.BackColor = ColorLb
    .TxtNmTipoFiltro.ForeColor = ColorFont
    .NmTipoFiltro.ForeColor = ColorFont
    
    '--- Fecha Inicial
    .LB_FechaIn.BackColor = ColorLb
    .TxtFechaIn.ForeColor = ColorFont
    .FechaIn.ForeColor = ColorFont
    
    '--- Fecha Final
    .LB_FechaFn.BackColor = ColorLb
    .TxtFechaFn.ForeColor = ColorFont
    .FechaFn.ForeColor = ColorFont
    
    '--- Regional
    .LB_Regional.BackColor = ColorLb
    .TxtRegional.ForeColor = ColorFont
    .Regional.ForeColor = ColorFont
    .LB_DropDown2.ForeColor = ColorFont
    .Regional.BackColor = ColorLb
    
    '---Empresa
    .LB_Empresa.BackColor = ColorLb
    .TxtEmpresa.ForeColor = ColorFont
    .Empresa.ForeColor = ColorFont
    .LB_DropDown3.ForeColor = ColorFont
    .Empresa.BackColor = ColorLb
    
    '--- Botones
    .LB_BtnFiltrar.ForeColor = ColorFontBtn
    .LB_BtnFiltrar.BorderColor = ColorBc1
    
    .LB_BtnVaciar.ForeColor = ColorFontBtn
    .LB_BtnVaciar.BorderColor = ColorBc1
    
    .LB_BtnReporte.ForeColor = ColorFontBtn
    .LB_BtnReporte.BorderColor = ColorBc1
 
    ' --- Sp
    .Sp1.BackColor = ColorLb
    .Sp2.BackColor = ColorLb
End With

End Sub


'--------------------------------
' Licencias - Personalizacion
'--------------------------------

'------------------------------------------------'
'Personalizar la Us BD_Licencias
'------------------------------------------------'
Sub Personailzar_BDLicencias()
Dim ColorEncabezado As Variant, ColorLb As Variant, ColorMenu As Variant, ColorFont  As Variant, ColorFontBtn As Variant, ColorBc1 As Variant
Dim ColorBarMenu, Colorbg As Variant, ColorBgTxt As Variant
ColorEncabezado = VBA.RGB(45, 70, 97) 'Color para los encabezados
ColorBarMenu = VBA.RGB(45, 70, 97) ' Color barrita de menu
Colorbg = RGB(45, 50, 80) ' Color del Back Ground
ColorLb = RGB(66, 70, 105) ' --- Color de las LB del filtro
ColorFont = RGB(192, 202, 210) ' --- Color de fuente
ColorFontBtn = RGB(66, 70, 105) ' --- Color de fuente para botones
ColorBc1 = VBA.RGB(249, 212, 185)

With BD_Licencias

    ' --- ListView
    .Datos.BackColor = ColorFont
'    .Datos.ForeColor = ColorFont
    
    '.BackColor = ColorBg
    .MenuBar.BackColor = ColorLb
    .Paginas.BackColor = Colorbg

    .Titulo_Base.ForeColor = ColorFont
    .Titulo_TotalReg.ForeColor = ColorFont
    .TotalReg.ForeColor = ColorFont
    
    ' --- Tipo Filtro
    .LB_FiltroPor.BackColor = ColorLb
    .TxtFiltroPor.ForeColor = ColorFont
    .FiltroPor.ForeColor = ColorFont
    .LB_DropDown1.ForeColor = ColorFont
    .FiltroPor.BackColor = ColorLb
    
    '--- Nombre Tipo Filtro
    .LB_NmTipoFiltro.BackColor = ColorLb
    .TxtNmTipoFiltro.ForeColor = ColorFont
    .NmTipoFiltro.ForeColor = ColorFont
    
    '--- Fecha Inicial
    .LB_FechaIn.BackColor = ColorLb
    .TxtFechaIn.ForeColor = ColorFont
    .FechaIn.ForeColor = ColorFont
    
    '--- Fecha Final
    .LB_FechaFn.BackColor = ColorLb
    .TxtFechaFn.ForeColor = ColorFont
    .FechaFn.ForeColor = ColorFont
    
    '--- Regional
    .LB_Regional.BackColor = ColorLb
    .TxtRegional.ForeColor = ColorFont
    .Regional.ForeColor = ColorFont
    .LB_DropDown2.ForeColor = ColorFont
    .Regional.BackColor = ColorLb
    
    '---Empresa
    .LB_Empresa.BackColor = ColorLb
    .TxtEmpresa.ForeColor = ColorFont
    .Empresa.ForeColor = ColorFont
    .LB_DropDown3.ForeColor = ColorFont
    .Empresa.BackColor = ColorLb
    
    '--- Botones
    .LB_BtnFiltrar.ForeColor = ColorFontBtn
    .LB_BtnFiltrar.BorderColor = ColorBc1
    
    .LB_BtnVaciar.ForeColor = ColorFontBtn
    .LB_BtnVaciar.BorderColor = ColorBc1
    
    .LB_BtnReporte.ForeColor = ColorFontBtn
    .LB_BtnReporte.BorderColor = ColorBc1
 
    ' --- Sp
    .Sp1.BackColor = ColorLb
    .Sp2.BackColor = ColorLb

End With
End Sub

'--------------------------------
' Retiros - Personalizacion
'--------------------------------

'------------------------------------------------'
'Personalizar la Us BD_Retiros
'------------------------------------------------'
Sub Personailzar_BDRetiros()
Dim ColorEncabezado As Variant, ColorLb As Variant, ColorMenu As Variant, ColorFont  As Variant, ColorFontBtn As Variant, ColorBc1 As Variant
Dim ColorBarMenu, Colorbg As Variant, ColorBgTxt As Variant
ColorEncabezado = VBA.RGB(45, 70, 97) 'Color para los encabezados
ColorBarMenu = VBA.RGB(45, 70, 97) ' Color barrita de menu
Colorbg = RGB(45, 50, 80) ' Color del Back Ground
ColorLb = RGB(66, 70, 105) ' --- Color de las LB del filtro
ColorFont = RGB(192, 202, 210) ' --- Color de fuente
ColorFontBtn = RGB(66, 70, 105) ' --- Color de fuente para botones
ColorBc1 = VBA.RGB(249, 212, 185)

With BD_Retiros

    ' --- ListView
    .Datos.BackColor = ColorFont
'    .Datos.ForeColor = ColorFont
    
    '.BackColor = ColorBg
    .MenuBar.BackColor = ColorLb
    .Paginas.BackColor = Colorbg

    .Titulo_Base.ForeColor = ColorFont
    .Titulo_TotalReg.ForeColor = ColorFont
    .TotalReg.ForeColor = ColorFont
    
    ' --- Tipo Filtro
    .LB_FiltroPor.BackColor = ColorLb
    .TxtFiltroPor.ForeColor = ColorFont
    .FiltroPor.ForeColor = ColorFont
    .LB_DropDown1.ForeColor = ColorFont
    .FiltroPor.BackColor = ColorLb
    
    '--- Nombre Tipo Filtro
    .LB_NmTipoFiltro.BackColor = ColorLb
    .TxtNmTipoFiltro.ForeColor = ColorFont
    .NmTipoFiltro.ForeColor = ColorFont
    
    '--- Fecha Inicial
    .LB_FechaIn.BackColor = ColorLb
    .TxtFechaIn.ForeColor = ColorFont
    .FechaIn.ForeColor = ColorFont
    
    '--- Fecha Final
    .LB_FechaFn.BackColor = ColorLb
    .TxtFechaFn.ForeColor = ColorFont
    .FechaFn.ForeColor = ColorFont
    
    '--- Regional
    .LB_Regional.BackColor = ColorLb
    .TxtRegional.ForeColor = ColorFont
    .Regional.ForeColor = ColorFont
    .LB_DropDown2.ForeColor = ColorFont
    .Regional.BackColor = ColorLb
    
    '---Empresa
    .LB_Empresa.BackColor = ColorLb
    .TxtEmpresa.ForeColor = ColorFont
    .Empresa.ForeColor = ColorFont
    .LB_DropDown3.ForeColor = ColorFont
    .Empresa.BackColor = ColorLb
    
    '--- Botones
    .LB_BtnFiltrar.ForeColor = ColorFontBtn
    .LB_BtnFiltrar.BorderColor = ColorBc1
    
    .LB_BtnVaciar.ForeColor = ColorFontBtn
    .LB_BtnVaciar.BorderColor = ColorBc1
    
    .LB_BtnReporte.ForeColor = ColorFontBtn
    .LB_BtnReporte.BorderColor = ColorBc1
 
    ' --- Sp
    .Sp1.BackColor = ColorLb
    .Sp2.BackColor = ColorLb
    
    
End With

End Sub

'---------------------------------------
' Suspensiones - Personalizacion
'---------------------------------------

'------------------------------------------------'
'Personalizar la Us BD_Suspensiones
'------------------------------------------------'
Sub Personailzar_BDSuspensiones()
Dim ColorEncabezado As Variant, ColorLb As Variant, ColorMenu As Variant, ColorFont  As Variant, ColorFontBtn As Variant, ColorBc1 As Variant
Dim ColorBarMenu, Colorbg As Variant, ColorBgTxt As Variant
ColorEncabezado = VBA.RGB(45, 70, 97) 'Color para los encabezados
ColorBarMenu = VBA.RGB(45, 70, 97) ' Color barrita de menu
Colorbg = RGB(45, 50, 80) ' Color del Back Ground
ColorLb = RGB(66, 70, 105) ' --- Color de las LB del filtro
ColorFont = RGB(192, 202, 210) ' --- Color de fuente
ColorFontBtn = RGB(66, 70, 105) ' --- Color de fuente para botones
ColorBc1 = VBA.RGB(249, 212, 185)

With BD_Suspensiones

    ' --- ListView
    .Datos.BackColor = ColorFont
'    .Datos.ForeColor = ColorFont
    
    '.BackColor = ColorBg
    .MenuBar.BackColor = ColorLb
    .Paginas.BackColor = Colorbg

    .Titulo_Base.ForeColor = ColorFont
    .Titulo_TotalReg.ForeColor = ColorFont
    .TotalReg.ForeColor = ColorFont
    
    ' --- Tipo Filtro
    .LB_FiltroPor.BackColor = ColorLb
    .TxtFiltroPor.ForeColor = ColorFont
    .FiltroPor.ForeColor = ColorFont
    .LB_DropDown1.ForeColor = ColorFont
    .FiltroPor.BackColor = ColorLb
    
    '--- Nombre Tipo Filtro
    .LB_NmTipoFiltro.BackColor = ColorLb
    .TxtNmTipoFiltro.ForeColor = ColorFont
    .NmTipoFiltro.ForeColor = ColorFont
    
    '--- Fecha Inicial
    .LB_FechaIn.BackColor = ColorLb
    .TxtFechaIn.ForeColor = ColorFont
    .FechaIn.ForeColor = ColorFont
    
    '--- Fecha Final
    .LB_FechaFn.BackColor = ColorLb
    .TxtFechaFn.ForeColor = ColorFont
    .FechaFn.ForeColor = ColorFont
    
    '--- Regional
    .LB_Regional.BackColor = ColorLb
    .TxtRegional.ForeColor = ColorFont
    .Regional.ForeColor = ColorFont
    .LB_DropDown2.ForeColor = ColorFont
    .Regional.BackColor = ColorLb
    
    '---Empresa
    .LB_Empresa.BackColor = ColorLb
    .TxtEmpresa.ForeColor = ColorFont
    .Empresa.ForeColor = ColorFont
    .LB_DropDown3.ForeColor = ColorFont
    .Empresa.BackColor = ColorLb
    
    '--- Botones
    .LB_BtnFiltrar.ForeColor = ColorFontBtn
    .LB_BtnFiltrar.BorderColor = ColorBc1
    
    .LB_BtnVaciar.ForeColor = ColorFontBtn
    .LB_BtnVaciar.BorderColor = ColorBc1
    
    .LB_BtnReporte.ForeColor = ColorFontBtn
    .LB_BtnReporte.BorderColor = ColorBc1
 
    ' --- Sp
    .Sp1.BackColor = ColorLb
    .Sp2.BackColor = ColorLb

End With
End Sub

'--------------------------------
' Vacaciones - Personalizacion
'--------------------------------

'------------------------------------------------'
'Personalizar la Us BD_Vacaciones
'------------------------------------------------'
Sub Personailzar_BDVacaciones()
Dim ColorEncabezado As Variant, ColorLb As Variant, ColorMenu As Variant, ColorFont  As Variant, ColorFontBtn As Variant, ColorBc1 As Variant
Dim ColorBarMenu, Colorbg As Variant, ColorBgTxt As Variant
ColorEncabezado = VBA.RGB(45, 70, 97) 'Color para los encabezados
ColorBarMenu = VBA.RGB(45, 70, 97) ' Color barrita de menu
Colorbg = RGB(45, 50, 80) ' Color del Back Ground
ColorLb = RGB(66, 70, 105) ' --- Color de las LB del filtro
ColorFont = RGB(192, 202, 210) ' --- Color de fuente
ColorFontBtn = RGB(66, 70, 105) ' --- Color de fuente para botones
ColorBc1 = VBA.RGB(249, 212, 185)

With BD_Vacaciones

    ' --- ListView
    .Datos.BackColor = ColorFont
'    .Datos.ForeColor = ColorFont
    
    '.BackColor = ColorBg
    .MenuBar.BackColor = ColorLb
    .Paginas.BackColor = Colorbg

    .Titulo_Base.ForeColor = ColorFont
    .Titulo_TotalReg.ForeColor = ColorFont
    .TotalReg.ForeColor = ColorFont
    
    ' --- Tipo Filtro
    .LB_FiltroPor.BackColor = ColorLb
    .TxtFiltroPor.ForeColor = ColorFont
    .FiltroPor.ForeColor = ColorFont
    .LB_DropDown1.ForeColor = ColorFont
    .FiltroPor.BackColor = ColorLb
    
    '--- Nombre Tipo Filtro
    .LB_NmTipoFiltro.BackColor = ColorLb
    .TxtNmTipoFiltro.ForeColor = ColorFont
    .NmTipoFiltro.ForeColor = ColorFont
    
    '--- Fecha Inicial
    .LB_FechaIn.BackColor = ColorLb
    .TxtFechaIn.ForeColor = ColorFont
    .FechaIn.ForeColor = ColorFont
    
    '--- Fecha Final
    .LB_FechaFn.BackColor = ColorLb
    .TxtFechaFn.ForeColor = ColorFont
    .FechaFn.ForeColor = ColorFont
    
    '--- Regional
    .LB_Regional.BackColor = ColorLb
    .TxtRegional.ForeColor = ColorFont
    .Regional.ForeColor = ColorFont
    .LB_DropDown2.ForeColor = ColorFont
    .Regional.BackColor = ColorLb
    
    '---Empresa
    .LB_Empresa.BackColor = ColorLb
    .TxtEmpresa.ForeColor = ColorFont
    .Empresa.ForeColor = ColorFont
    .LB_DropDown3.ForeColor = ColorFont
    .Empresa.BackColor = ColorLb
    
    '--- Botones
    .LB_BtnFiltrar.ForeColor = ColorFontBtn
    .LB_BtnFiltrar.BorderColor = ColorBc1
    
    .LB_BtnVaciar.ForeColor = ColorFontBtn
    .LB_BtnVaciar.BorderColor = ColorBc1
    
    .LB_BtnReporte.ForeColor = ColorFontBtn
    .LB_BtnReporte.BorderColor = ColorBc1
 
    ' --- Sp
    .Sp1.BackColor = ColorLb
    .Sp2.BackColor = ColorLb
End With

End Sub


'--------------------------------
' Consolidado - Personalizacion
'--------------------------------

'-----------------------------'
'Personalizar la Us Raiz
'-----------------------------'
Sub Personailzar_Raiz()
Dim ColorLb As Variant, ColorBarMenu As Variant, ColorBg1 As Variant, ColorBg2 As Variant, ColorBg3 As Variant, ColorBg4 As Variant, ColorBg5 As Variant, ColorBg6 As Variant, ColorBg7 As Variant
ColorBarMenu = VBA.RGB(56, 56, 56) ' Color barrita de menu
ColorLb = RGB(77, 77, 81) ' --- Color de las LB del filtro
ColorBg1 = RGB(245, 141, 127) ' Color del Back Ground
ColorBg2 = RGB(128, 136, 244) ' Color del Back Ground
ColorBg3 = RGB(245, 178, 126) ' Color del Back Ground
ColorBg4 = RGB(127, 195, 166) ' Color del Back Ground
ColorBg5 = RGB(237, 89, 128) ' Color del Back Ground
ColorBg6 = RGB(79, 155, 239) ' Color del Back Ground
ColorBg7 = RGB(233, 110, 93) ' Color del Back Ground

With Raiz

End With
End Sub
'------------------------------------------------'
'Personalizar la Us BD_Consolidado
'------------------------------------------------'
Sub Personailzar_BDConsolidado()
Dim ColorEncabezado As Variant, ColorLb As Variant, ColorMenu As Variant, ColorFont  As Variant, ColorFontBtn As Variant, ColorBc1 As Variant
Dim ColorBarMenu, Colorbg As Variant, ColorBgTxt As Variant
ColorEncabezado = VBA.RGB(45, 70, 97) 'Color para los encabezados
ColorBarMenu = VBA.RGB(45, 70, 97) ' Color barrita de menu
Colorbg = RGB(45, 50, 80) ' Color del Back Ground
ColorLb = RGB(66, 70, 105) ' --- Color de las LB del filtro
ColorFont = RGB(192, 202, 210) ' --- Color de fuente
ColorFontBtn = RGB(66, 70, 105) ' --- Color de fuente para botones
ColorBc1 = VBA.RGB(249, 212, 185)

With BD_Consolidado

    ' --- ListView
    .Datos.BackColor = ColorFont
'    .Datos.ForeColor = ColorFont
    
    '.BackColor = ColorBg
    .MenuBar.BackColor = ColorLb
    .Paginas.BackColor = Colorbg

    .Titulo_Base.ForeColor = ColorFont
    .Titulo_TotalReg.ForeColor = ColorFont
    .TotalReg.ForeColor = ColorFont
    
    ' --- Tipo Filtro
    .LB_FiltroPor.BackColor = ColorLb
    .TxtFiltroPor.ForeColor = ColorFont
    .FiltroPor.ForeColor = ColorFont
    .LB_DropDown1.ForeColor = ColorFont
    .FiltroPor.BackColor = ColorLb
    
    '--- Nombre Tipo Filtro
    .LB_NmTipoFiltro.BackColor = ColorLb
    .TxtNmTipoFiltro.ForeColor = ColorFont
    .NmTipoFiltro.ForeColor = ColorFont
    
    '--- Fecha Inicial
    .LB_FechaIn.BackColor = ColorLb
    .TxtFechaIn.ForeColor = ColorFont
    .FechaIn.ForeColor = ColorFont
    
    '--- Fecha Final
    .LB_FechaFn.BackColor = ColorLb
    .TxtFechaFn.ForeColor = ColorFont
    .FechaFn.ForeColor = ColorFont
    
    '--- Regional
    .LB_Regional.BackColor = ColorLb
    .TxtRegional.ForeColor = ColorFont
    .Regional.ForeColor = ColorFont
    .LB_DropDown2.ForeColor = ColorFont
    .Regional.BackColor = ColorLb
    
    '---Empresa
    .LB_Empresa.BackColor = ColorLb
    .TxtEmpresa.ForeColor = ColorFont
    .Empresa.ForeColor = ColorFont
    .LB_DropDown3.ForeColor = ColorFont
    .Empresa.BackColor = ColorLb
    
    '---TipoNovedad
    .LB_TipoNovedad.BackColor = ColorLb
    .TxtTipoNovedad.ForeColor = ColorFont
    .TipoNovedad.ForeColor = ColorFont
    .LB_DropDown4.ForeColor = ColorFont
    .TipoNovedad.BackColor = ColorLb
    
    '--- Botones
    .LB_BtnFiltrar.ForeColor = ColorFontBtn
    .LB_BtnFiltrar.BorderColor = ColorBc1
    
    .LB_BtnVaciar.ForeColor = ColorFontBtn
    .LB_BtnVaciar.BorderColor = ColorBc1
    
    .LB_BtnReporte.ForeColor = ColorFontBtn
    .LB_BtnReporte.BorderColor = ColorBc1
 
    ' --- Sp
    .Sp1.BackColor = ColorLb
    .Sp2.BackColor = ColorLb
End With
End Sub

'------------------------------------------------'
'Agregar Iconos a  la Us BD_Ingresos
'------------------------------------------------'
Sub Iconos_Ingresos()

Call BD_RutasAcceso
    Dim Root, rta As String
    rta = Funcion_Look("'IC_Incapacidades'", Cnn_Rutas, "Image_List", "Ruta_Conexion", "TB_RutasImageList")
    Root = PublicVariants_RedConection & rta

Dim Cod, ruta, Png, CRp As String
Dim i, CantIc, CantRp As Long

Cod = "\ICINC_"
CRp = "\RPINC_"
CantIc = 9
CantRp = 1
Png = ".JPG"

With BD_Ingresos.Iconos
    .ImageWidth = 26
    .ImageHeight = 26
End With

With BD_Ingresos.Iconos.ListImages
    .Clear
    For i = 1 To CantIc
        ruta = Root & Cod & i & Png
        .Add , Cod & i, LoadPicture(ruta)
    Next i
End With

Set BD_Ingresos.Menu.ImageList = BD_Ingresos.Iconos

End Sub

'------------------------------------------------'
'Agregar Iconos a  la Us BD_Licencias
'------------------------------------------------'
Sub Iconos_Licencias()

Call BD_RutasAcceso
    Dim Root, rta As String
    rta = Funcion_Look("'IC_Incapacidades'", Cnn_Rutas, "Image_List", "Ruta_Conexion", "TB_RutasImageList")
    Root = PublicVariants_RedConection & rta

Dim Cod, ruta, Png, CRp As String
Dim i, CantIc, CantRp As Long

Cod = "\ICINC_"
CRp = "\RPINC_"
CantIc = 9
CantRp = 1
Png = ".JPG"

With BD_Licencias.Iconos
    .ImageWidth = 26
    .ImageHeight = 26
End With

With BD_Licencias.Iconos.ListImages
    .Clear
    For i = 1 To CantIc
        ruta = Root & Cod & i & Png
        .Add , Cod & i, LoadPicture(ruta)
    Next i
End With

Set BD_Licencias.Menu.ImageList = BD_Licencias.Iconos

End Sub

'------------------------------------------------'
'Agregar Iconos a  la Us BD_Retiros
'------------------------------------------------'
Sub Iconos_Retiros()

Call BD_RutasAcceso
    Dim Root, rta As String
    rta = Funcion_Look("'IC_Incapacidades'", Cnn_Rutas, "Image_List", "Ruta_Conexion", "TB_RutasImageList")
    Root = PublicVariants_RedConection & rta

Dim Cod, ruta, Png, CRp As String
Dim i, CantIc, CantRp As Long

Cod = "\ICINC_"
CRp = "\RPINC_"
CantIc = 10
CantRp = 1
Png = ".JPG"

With BD_Retiros.Iconos
    .ImageWidth = 26
    .ImageHeight = 26
End With

With BD_Retiros.Iconos.ListImages
    .Clear
    For i = 1 To CantIc
        ruta = Root & Cod & i & Png
        .Add , Cod & i, LoadPicture(ruta)
    Next i
End With

Set BD_Retiros.Menu.ImageList = BD_Retiros.Iconos

End Sub

'------------------------------------------------'
'Agregar Iconos a  la Us BD_Suspensiones
'------------------------------------------------'
Sub Iconos_Suspensiones()

Call BD_RutasAcceso
    Dim Root, rta As String
    rta = Funcion_Look("'IC_Incapacidades'", Cnn_Rutas, "Image_List", "Ruta_Conexion", "TB_RutasImageList")
    Root = PublicVariants_RedConection & rta

Dim Cod, ruta, Png, CRp As String
Dim i, CantIc, CantRp As Long

Cod = "\ICINC_"
CRp = "\RPINC_"
CantIc = 9
CantRp = 1
Png = ".JPG"

With BD_Suspensiones.Iconos
    .ImageWidth = 26
    .ImageHeight = 26
End With

With BD_Suspensiones.Iconos.ListImages
    .Clear
    For i = 1 To CantIc
        ruta = Root & Cod & i & Png
        .Add , Cod & i, LoadPicture(ruta)
    Next i
End With

Set BD_Suspensiones.Menu.ImageList = BD_Suspensiones.Iconos

End Sub

'------------------------------------------------'
'Agregar Iconos a  la Us BD_Vacaciones
'------------------------------------------------'
Sub Iconos_Vacaciones()

Call BD_RutasAcceso
    Dim Root, rta As String
    rta = Funcion_Look("'IC_Incapacidades'", Cnn_Rutas, "Image_List", "Ruta_Conexion", "TB_RutasImageList")
    Root = PublicVariants_RedConection & rta

Dim Cod, ruta, Png, CRp As String
Dim i, CantIc, CantRp As Long

Cod = "\ICINC_"
CRp = "\RPINC_"
CantIc = 9
CantRp = 1
Png = ".JPG"

With BD_Vacaciones.Iconos
    .ImageWidth = 26
    .ImageHeight = 26
End With

With BD_Vacaciones.Iconos.ListImages
    .Clear
    For i = 1 To CantIc
        ruta = Root & Cod & i & Png
        .Add , Cod & i, LoadPicture(ruta)
    Next i
End With

Set BD_Vacaciones.Menu.ImageList = BD_Vacaciones.Iconos

End Sub

'------------------------------------------------'
'Agregar Iconos a  la Us BD_Consolidado
'------------------------------------------------'
Sub Iconos_Consolidado()

Call BD_RutasAcceso
    Dim Root, rta As String
    rta = Funcion_Look("'IC_Incapacidades'", Cnn_Rutas, "Image_List", "Ruta_Conexion", "TB_RutasImageList")
    Root = PublicVariants_RedConection & rta

Dim Cod, ruta, Png, CRp As String
Dim i, CantIc, CantRp As Long

Cod = "\ICINC_"
CRp = "\RPINC_"
CantIc = 16
CantRp = 1
Png = ".JPG"

With BD_Consolidado.Iconos
    .ImageWidth = 26
    .ImageHeight = 26
End With

With BD_Consolidado.Iconos.ListImages
    .Clear
    For i = 1 To CantIc
        ruta = Root & Cod & i & Png
        .Add , Cod & i, LoadPicture(ruta)
    Next i
End With

Set BD_Consolidado.Menu.ImageList = BD_Consolidado.Iconos

End Sub

'------------------------------------------------'
'Personalizar la Us Registro_Ingresos
'------------------------------------------------'
Sub Personalizar_RegistroIngresos()
'Personalizacion
Dim ColorBase As Variant
Dim ColorShadow As Variant
Dim ColorEncabezado As Variant
Dim colorBorde As Variant
ColorBase = VBA.RGB(235, 235, 235) 'Color de La userform
ColorShadow = VBA.RGB(48, 49, 56) 'Color para la barra tipo sombra
ColorEncabezado = VBA.RGB(45, 70, 97) 'Color para los encabezados
colorBorde = VBA.RGB(217, 217, 217) 'Color para los bordes

With Registro_Ingresos
.BackColor = ColorBase

'Encabezados
    .TxtDatos.BackColor = ColorEncabezado
    .TxtCentro.BackColor = ColorEncabezado
    .TxtCargo.BackColor = ColorEncabezado
    .TxtNotas.BackColor = ColorEncabezado

End With

End Sub
Sub Personalizar_RegistroLicencias()
'Personalizacion
Dim ColorBase As Variant
Dim ColorShadow As Variant
Dim ColorEncabezado As Variant
Dim colorBorde As Variant
ColorBase = VBA.RGB(235, 235, 235) 'Color de La userform
ColorShadow = VBA.RGB(48, 49, 56) 'Color para la barra tipo sombra
ColorEncabezado = VBA.RGB(29, 93, 35) 'Color para los encabezados
colorBorde = VBA.RGB(217, 217, 217) 'Color para los bordes

With Registro_Licencias
.BackColor = ColorBase
'Encabezados
.TxtDatos.BackColor = ColorEncabezado
.TxtFechas.BackColor = ColorEncabezado
.TxtNotas.BackColor = ColorEncabezado
End With

End Sub
Sub Personalizar_RegistroRetiros()
'Personalizacion
Dim ColorBase As Variant
Dim ColorShadow As Variant
Dim ColorEncabezado As Variant
Dim colorBorde As Variant
ColorBase = VBA.RGB(235, 235, 235) 'Color de La userform
ColorShadow = VBA.RGB(48, 49, 56) 'Color para la barra tipo sombra
ColorEncabezado = VBA.RGB(45, 70, 97) 'Color para los encabezados
colorBorde = VBA.RGB(217, 217, 217) 'Color para los bordes

With Registro_Retiros
.BackColor = ColorBase
'Encabezados
    .TxtDatos.BackColor = ColorEncabezado
    .TxtMotivos.BackColor = ColorEncabezado
    .TxtNotas.BackColor = ColorEncabezado

End With

End Sub
Sub Personalizar_RegistroSuspension()
'Personalizacion
Dim ColorBase As Variant
Dim ColorShadow As Variant
Dim ColorEncabezado As Variant
Dim colorBorde As Variant
ColorBase = VBA.RGB(235, 235, 235) 'Color de La userform
ColorShadow = VBA.RGB(48, 49, 56) 'Color para la barra tipo sombra
ColorEncabezado = VBA.RGB(29, 93, 35) 'Color para los encabezados
colorBorde = VBA.RGB(217, 217, 217) 'Color para los bordes

With Registro_Suspensiones
.BackColor = ColorBase
'Encabezados
    .TxtDatos.BackColor = ColorEncabezado
    .TxtFechas.BackColor = ColorEncabezado
    .TxtNotas.BackColor = ColorEncabezado
End With

End Sub

Sub Personalizar_RegistroVacaciones()
'Personalizacion
Dim ColorBase As Variant
Dim ColorShadow As Variant
Dim ColorEncabezado As Variant
Dim colorBorde As Variant
ColorBase = VBA.RGB(235, 235, 235) 'Color de La userform
ColorShadow = VBA.RGB(224, 224, 224) 'Color para la barra tipo sombra
ColorEncabezado = VBA.RGB(45, 70, 97) 'Color para los encabezados
colorBorde = VBA.RGB(217, 217, 217) 'Color para los bordes

With Registro_Vacaciones
.BackColor = ColorBase
'Encabezados
    .TxtDatos.BackColor = ColorEncabezado
    .TxtFechas.BackColor = ColorEncabezado
    .TxtNotas.BackColor = ColorEncabezado
End With

End Sub

'------------------------------------------------------------------------'
'Personalizar las Us que muestran el detalle de las novedades
'------------------------------------------------------------------------'
Sub Personalizar_DetalleNovedades()
Dim TipoNovedad As String
Dim ColorBase As Variant
Dim ColorShadow As Variant
Dim ColorEncabezado1 As Variant, ColorEncabezado2 As Variant
Dim colorBorde As Variant
Dim EcLB  As MSForms.Label
Dim i As Long

On Error Resume Next
TipoNovedad = Resumen.Datos.List(Resumen.Datos.ListIndex, 5)
ColorBase = VBA.RGB(235, 235, 235) 'Color de La userform
ColorShadow = VBA.RGB(224, 224, 224) 'Color para la barra tipo sombra
ColorEncabezado1 = VBA.RGB(45, 70, 97)
ColorEncabezado2 = VBA.RGB(29, 93, 35)


Select Case PublicVariants_TipNovedad
    
    ''' Us Detalle_Incapacidades
    Case "INCAPACIDAD"
        With Detalle_Incapacidades
            .BackColor = ColorBase
            ' Encabezados
            .TxtCodigo.BackColor = ColorEncabezado2
            .TxtCargo.BackColor = ColorEncabezado2
            .TxtCedula.BackColor = ColorEncabezado2
            .TxtConcepto.BackColor = ColorEncabezado2
            .TxtDias.BackColor = ColorEncabezado2
            .TxtDocumentacion.BackColor = ColorEncabezado2
            .TxtDso.BackColor = ColorEncabezado2
            .TxtEmpresa.BackColor = ColorEncabezado2
            .TxtEntVlPago.BackColor = ColorEncabezado2
            .TxtEps.BackColor = ColorEncabezado2
            .TxtEstado.BackColor = ColorEncabezado2
            .TxtFecha.BackColor = ColorEncabezado2
            .TxtFechaFn.BackColor = ColorEncabezado2
            .TxtFechaIn.BackColor = ColorEncabezado2
            .TxtFechaPago.BackColor = ColorEncabezado2
            .TxtMesAño.BackColor = ColorEncabezado2
            .TxtNombre.BackColor = ColorEncabezado2
            .TxtNomina.BackColor = ColorEncabezado2
            .TxtNovedad.BackColor = ColorEncabezado2
            .TxtNtCruce.BackColor = ColorEncabezado2
            .TxtNtPago.BackColor = ColorEncabezado2
            .TxtPro.BackColor = ColorEncabezado2
            .TxtRadicado.BackColor = ColorEncabezado2
            .TxtRegional.BackColor = ColorEncabezado2
            .TxtTipIncapacidad.BackColor = ColorEncabezado2
            .TxtVlEntidad.BackColor = ColorEncabezado2
            .TxtVlPatrono.BackColor = ColorEncabezado2
            .Txt_NmDiagnostico.BackColor = ColorEncabezado2

            'Sombras
            .Sw1.BackColor = ColorShadow
            .Sw2.BackColor = ColorShadow
            .Sw3.BackColor = ColorShadow
            .Sw4.BackColor = ColorShadow
            .Sw5.BackColor = ColorShadow
            .Sw6.BackColor = ColorShadow
            .RdoSw1.BackColor = ColorShadow
            .RdoSw2.BackColor = ColorShadow
            .RdoSw3.BackColor = ColorShadow
            .RdoSw4.BackColor = ColorShadow
            .CadSw1.BackColor = ColorShadow
            .CadSw2.BackColor = ColorShadow
            .CadSw3.BackColor = ColorShadow
            .CadSw4.BackColor = ColorShadow
            .CadSw5.BackColor = ColorShadow
            .CadSw6.BackColor = ColorShadow
            
            
        End With

    ' Us BD_Ingresos
    Case "INGRESO"
        With Detalle_Ingresos
            .BackColor = ColorBase
            .TxtCargo.BackColor = ColorEncabezado1
            .TxtCedula.BackColor = ColorEncabezado1
            .TxtCodigo.BackColor = ColorEncabezado1
            .TxtCodigoAsesor.BackColor = ColorEncabezado1
            .TxtConcepto.BackColor = ColorEncabezado1
            .TxtEmpresa.BackColor = ColorEncabezado1
            .TxtEps.BackColor = ColorEncabezado1
            .TxtFecha.BackColor = ColorEncabezado1
            .TxtFechaIn.BackColor = ColorEncabezado1
            .TxtMesAño.BackColor = ColorEncabezado1
            .TxtNombre.BackColor = ColorEncabezado1
            .TxtNovedad.BackColor = ColorEncabezado1
            .TxtRegional.BackColor = ColorEncabezado1
            .TxtSalario.BackColor = ColorEncabezado1
            .TxtTipNovedad.BackColor = ColorEncabezado1
            .TxtEstadoAfiliacion.BackColor = ColorEncabezado1
            .Sw1.BackColor = ColorShadow
            .Sw2.BackColor = ColorShadow
            .Sw3.BackColor = ColorShadow
            .Sw4.BackColor = ColorShadow
            .Sw5.BackColor = ColorShadow
            .Sw6.BackColor = ColorShadow
        End With
    
    
    ' --- Detalle Licencias
    Case "LICENCIA"
        With Detalle_Licencias
            .TxtCargo.BackColor = ColorEncabezado2
            .TxtCedula.BackColor = ColorEncabezado2
            .TxtCodigo.BackColor = ColorEncabezado2
            .TxtConcepto.BackColor = ColorEncabezado2
            .TxtDias.BackColor = ColorEncabezado2
            .TxtEmpresa.BackColor = ColorEncabezado2
            .TxtFecha.BackColor = ColorEncabezado2
            .TxtFechaFn.BackColor = ColorEncabezado2
            .TxtFechaIn.BackColor = ColorEncabezado2
            .TxtMesAño.BackColor = ColorEncabezado2
            .TxtNombre.BackColor = ColorEncabezado2
            .TxtNovedad.BackColor = ColorEncabezado2
            .TxtRegional.BackColor = ColorEncabezado2
            .TxtTipLicencia.BackColor = ColorEncabezado2
            .TxtTipNovedad.BackColor = ColorEncabezado2
            .Sw1.BackColor = ColorShadow
            .Sw2.BackColor = ColorShadow
            .Sw3.BackColor = ColorShadow
            .Sw4.BackColor = ColorShadow
            .Sw5.BackColor = ColorShadow
            .Sw6.BackColor = ColorShadow
        End With
        
     ' --- Detalle Retiros
    Case "RETIRO"
        With Detalle_Retiros
            .TxtCargo.BackColor = ColorEncabezado1
            .TxtCedula.BackColor = ColorEncabezado1
            .TxtCodigo.BackColor = ColorEncabezado1
            .TxtConcepto.BackColor = ColorEncabezado1
            .TxtEmpresa.BackColor = ColorEncabezado1
            .TxtEstado.BackColor = ColorEncabezado1
            .TxtFecha.BackColor = ColorEncabezado1
            .TxtFechaFn.BackColor = ColorEncabezado1
            .TxtFechaLimite.BackColor = ColorEncabezado1
            .TxtLiquidacion.BackColor = ColorEncabezado1
            .TxtMesAño.BackColor = ColorEncabezado1
            .TxtNombre.BackColor = ColorEncabezado1
            .TxtNovedad.BackColor = ColorEncabezado1
            .TxtRegional.BackColor = ColorEncabezado1
            .TxtTipNovedad.BackColor = ColorEncabezado1
            .TxtTipRetiro.BackColor = ColorEncabezado1
            .TxtDocumento.BackColor = ColorEncabezado1
            .TxtViaEntrega.BackColor = ColorEncabezado1
            .TxtFechaRecibido.BackColor = ColorEncabezado1
            .Sw1.BackColor = ColorShadow
            .Sw2.BackColor = ColorShadow
            .Sw3.BackColor = ColorShadow
            .Sw4.BackColor = ColorShadow
            .Sw5.BackColor = ColorShadow
            .Sw6.BackColor = ColorShadow
        
            For i = 1 To 5
                Set EcLB = .controls("BgEc_" & i)
                EcLB.BackColor = ColorEncabezado1
            Next i
        
        End With
        
    ' --- Detalle Suspension
    Case "SUSPENSION"
        With Detalle_Suspensiones
            .TxtCargo.BackColor = ColorEncabezado2
            .TxtCedula.BackColor = ColorEncabezado2
            .TxtCodigo.BackColor = ColorEncabezado2
            .TxtConcepto.BackColor = ColorEncabezado2
            .TxtDias.BackColor = ColorEncabezado2
            .TxtEmpresa.BackColor = ColorEncabezado2
            .TxtFecha.BackColor = ColorEncabezado2
            .TxtFechaFn.BackColor = ColorEncabezado2
            .TxtFechaIn.BackColor = ColorEncabezado2
            .TxtMesAño.BackColor = ColorEncabezado2
            .TxtNombre.BackColor = ColorEncabezado2
            .TxtNovedad.BackColor = ColorEncabezado2
            .TxtRegional.BackColor = ColorEncabezado2
            .TxtTipNovedad.BackColor = ColorEncabezado2
            .Sw1.BackColor = ColorShadow
            .Sw2.BackColor = ColorShadow
            .Sw3.BackColor = ColorShadow
            .Sw4.BackColor = ColorShadow
            .Sw5.BackColor = ColorShadow
            .Sw6.BackColor = ColorShadow
        End With
        
    ' --- Detalle Vacaciones
    Case "VACACIONES"
        With Detalle_Vacaciones
            .TxtCargo.BackColor = ColorEncabezado1
            .TxtCedula.BackColor = ColorEncabezado1
            .TxtCodigo.BackColor = ColorEncabezado1
            .TxtConcepto.BackColor = ColorEncabezado1
            .TxtDiasFn.BackColor = ColorEncabezado1
            .TxtDiasIn.BackColor = ColorEncabezado1
            .TxtEmpresa.BackColor = ColorEncabezado1
            .TxtEstado.BackColor = ColorEncabezado1
            .TxtFecha.BackColor = ColorEncabezado1
            .TxtFechaFn.BackColor = ColorEncabezado1
            .TxtFechaIn.BackColor = ColorEncabezado1
            .TxtMesAño.BackColor = ColorEncabezado1
            .TxtNombre.BackColor = ColorEncabezado1
            .TxtNovedad.BackColor = ColorEncabezado1
            .TxtPeriodo.BackColor = ColorEncabezado1
            .TxtRegional.BackColor = ColorEncabezado1
            .TxtTipNovedad.BackColor = ColorEncabezado1
            .TxtDetalle.BackColor = ColorEncabezado1
            .TxtFechaAct.BackColor = ColorEncabezado1
            .Sw1.BackColor = ColorShadow
            .Sw2.BackColor = ColorShadow
            .Sw3.BackColor = ColorShadow
            .Sw4.BackColor = ColorShadow
            .Sw5.BackColor = ColorShadow
            .Sw6.BackColor = ColorShadow
            
            For i = 1 To 5
                Set EcLB = .controls("BgEc_" & i)
                EcLB.BackColor = ColorEncabezado1
            Next i
            
        End With
    Case Else
        MsgBox "El tipo de novedad no es reconocido - " & ValorBusqueda, vbExclamation
        Exit Sub
End Select
On Error GoTo 0

End Sub

Sub Personalizar_Contraseña()

Dim Color As Variant
Dim ColorShadow As Variant
Dim ColorEncabezado As Variant
Dim colorBorde As Variant
Color = VBA.RGB(245, 245, 245) 'Color de La userform
ColorShadow = VBA.RGB(224, 224, 224) 'Color para la barra tipo sombra
ColorEncabezado = VBA.RGB(39, 40, 45) 'Color para los encabezados
colorBorde = VBA.RGB(217, 217, 217) 'Color para los bordes

With Contraseña
    .Shadow.BackColor = ColorShadow
    .BackColor = Color
End With

End Sub

Sub Personalizar_Detalle()
Dim TipoNovedad As String
Dim ColorBase As Variant
Dim ColorShadow As Variant
Dim ColorEncabezado1 As Variant, ColorEncabezado2 As Variant
Dim colorBorde As Variant

On Error Resume Next
TipoNovedad = Resumen.Datos.List(Resumen.Datos.ListIndex, 5)
ColorBase = VBA.RGB(235, 235, 235) 'Color de La userform
ColorShadow = VBA.RGB(224, 224, 224) 'Color para la barra tipo sombra
ColorEncabezado1 = VBA.RGB(45, 70, 97)
ColorEncabezado2 = VBA.RGB(29, 93, 35)

With Detalle
    .TxtCargo.BackColor = ColorEncabezado1
    .TxtCedula.BackColor = ColorEncabezado1
    .TxtCodigo.BackColor = ColorEncabezado1
    .TxtConcepto.BackColor = ColorEncabezado1
    .TxtDias.BackColor = ColorEncabezado1
    .TxtEmpresa.BackColor = ColorEncabezado1
    .TxtFecha.BackColor = ColorEncabezado1
    .TxtFechaFn.BackColor = ColorEncabezado1
    .TxtFechaIn.BackColor = ColorEncabezado1
    .TxtMesAño.BackColor = ColorEncabezado1
    .TxtNombre.BackColor = ColorEncabezado1
    .TxtNovedad.BackColor = ColorEncabezado1
    .TxtRegional.BackColor = ColorEncabezado1
    .TxtTipNovedad.BackColor = ColorEncabezado1
    .Sw1.BackColor = ColorShadow
    .Sw2.BackColor = ColorShadow
    .Sw3.BackColor = ColorShadow
    .Sw4.BackColor = ColorShadow
    .Sw5.BackColor = ColorShadow
    .Sw6.BackColor = ColorShadow
End With

End Sub
