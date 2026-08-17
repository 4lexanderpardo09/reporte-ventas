Attribute VB_Name = "MD_LookupForm"
Sub TempLookupForm()
Call lkpStandar("Código Ciudad", "Nombre Ciudad", 450, 350)
 MsgBox LookupForm.GetValueLookupForm( _
                                    "BD_Catalogos", _
                                    "Ciudades", _
                                    "cmpCodigo_Ciudad", _
                                    "cmpCodigo_Ciudad", _
                                    Array( _
                                    Array("cmpCodigo_Ciudad", 80), _
                                    Array("Nombre_Ciudad", 150), _
                                    Array("Nombre_Departamento", 150)) _
                                    )
    
End Sub

' --------------------------------------------------------------------------
' --- Parametrización del formulario segun la consulta solicitada
' --------------------------------------------------------------------------

' --- Consulta Estandar con dos filtros
Sub lkpStandar(nmFiltros As Variant, hFomr As Long, wForm As Long, Optional ByVal numFtos As Integer = 1)
    
    If numFtos > 4 Or numFtos = 0 Then numFtos = 1
    With LookupForm
        .Height = hFomr
        .Width = wForm
        
        .lvData.Height = .Height - 96
        .lvData.Width = .Width - 21
        .lvData.Top = 60
        .lvData.Left = 6
        
        ' --- Filtro 1
        .lblFiltro1.Top = .lvData.Top - ((.txtFiltro1.Height + 6) + (.lblFiltro1.Height))
        .lblFiltro1.Left = .lvData.Left
        .lblFiltro1.Width = .lvData.Width / numFtos
        .txtFiltro1.Top = .lvData.Top - ((.txtFiltro1.Height + 6))
        .txtFiltro1.Left = .lvData.Left
        .txtFiltro1.Width = .lvData.Width / numFtos
        .txtFiltro1.Visible = True
        .lblFiltro1.Caption = nmFiltros(0)
        
        ' --- Filtro 2
        If numFtos >= 2 Then
            .lblFiltro2.Top = .lvData.Top - ((.txtFiltro2.Height + 6) + (.lblFiltro1.Height))
            .lblFiltro2.Left = .lvData.Left + .lblFiltro1.Width
            .lblFiltro2.Width = .lvData.Width / numFtos
            .txtFiltro2.Top = .lvData.Top - ((.txtFiltro2.Height + 6))
            .txtFiltro2.Left = .lvData.Left + .txtFiltro1.Width
            .txtFiltro2.Width = .lvData.Width / numFtos
            .txtFiltro2.Visible = True
            .lblFiltro2.Caption = nmFiltros(1)
        End If
        
        ' --- Filtro 3
        If numFtos >= 3 Then
            .lblFiltro3.Top = .lvData.Top - ((.txtFiltro3.Height + 6) + (.lblFiltro1.Height))
            .lblFiltro3.Left = .lvData.Left + (.lblFiltro1.Width * 2)
            .lblFiltro3.Width = .lvData.Width / numFtos
            .txtFiltro3.Top = .lvData.Top - ((.txtFiltro3.Height + 6))
            .txtFiltro3.Left = .lvData.Left + (.txtFiltro1.Width * 2)
            .txtFiltro3.Width = .lvData.Width / numFtos
            .txtFiltro3.Visible = True
            .lblFiltro3.Caption = nmFiltros(2)
        End If
        
        ' --- Filtro 4
        If numFtos >= 4 Then
            .lblFiltro4.Top = .lvData.Top - ((.txtFiltro4.Height + 6) + (.lblFiltro1.Height))
            .lblFiltro4.Left = .lvData.Left + (.lblFiltro1.Width * 3)
            .lblFiltro4.Width = .lvData.Width / numFtos
            .txtFiltro4.Top = .lvData.Top - ((.txtFiltro4.Height + 6))
            .txtFiltro4.Left = .lvData.Left + (.txtFiltro1.Width * 3)
            .txtFiltro4.Width = .lvData.Width / numFtos
            .txtFiltro4.Visible = True
            .lblFiltro4.Caption = nmFiltros(3)
        End If

        '--- Botones
        .frmActionButtons.Top = 0
        .frmActionButtons.Left = 0
        .frmActionButtons.Width = .Width
        .frmActionButtons.Caption = Clear
        .frmActionButtons.Height = .cmdConsulta.Height + 3
        .frmActionButtons.SpecialEffect = fmSpecialEffectFlat
        
        .cmdConsulta.Top = 1.5
        .cmdLimpiar.Top = 1.5
        .cmdCerrar.Top = 1.5
        .cmdConsulta.Left = (.frmActionButtons.Left + (.frmActionButtons.Width / 2)) - ((.cmdConsulta.Width + (.cmdLimpiar.Width / 2)) + 3)
        .cmdLimpiar.Left = .cmdConsulta.Left + (.cmdLimpiar.Width + 3)
        .cmdCerrar.Left = .cmdLimpiar.Left + (.cmdCerrar.Width + 3)
        
        .cmdConsultaPressed.Top = .cmdConsulta.Top
        .cmdConsultaPressed.Left = .cmdConsulta.Left
        .cmdCerrarPressed.Top = .cmdCerrar.Top
        .cmdCerrarPressed.Left = .cmdCerrar.Left
        .cmdLimpiarPressed.Top = .cmdLimpiar.Top
        .cmdLimpiarPressed.Left = .cmdLimpiar.Left

    End With
End Sub

Public Function ResolveLookupValue( _
    ByVal nmData As String, _
    ByVal ValorIngresado As String, _
    ByVal Tabla As String, _
    ByVal CampoID As String, _
    ByVal CampoTexto As String, _
    Optional ByRef ValorID As Variant _
) As Boolean

    Dim db As New CDataAccess
    Dim rs As ADODB.Recordset
    Dim SQL As String

    ValorIngresado = Trim(ValorIngresado)

    If ValorIngresado = "" Then
        ResolveLookupValue = False
        Exit Function
    End If

    db.Initialize RedDataBase(nmData)

    SQL = "SELECT " & CampoID & ", " & CampoTexto & _
          " FROM " & Tabla & _
          " WHERE " & CampoTexto & " LIKE '%" & Replace(ValorIngresado, "'", "''") & "%'"

    Set rs = db.ExecuteSQL(SQL)

    Select Case rs.RecordCount
        Case 0
            ResolveLookupValue = False
            PublicVariants_Condicional = 1
        Case 1
            ValorID = rs.Fields(CampoID).Value
            PublicVariants_Condicional = 1
            PublicVariants_TempValue = rs.Fields(CampoTexto).Value
            ResolveLookupValue = True
        Case Else
            ResolveLookupValue = False
            PublicVariants_Condicional = 0
    End Select

    rs.Close
    db.CloseBD
    Set rs = Nothing

End Function

