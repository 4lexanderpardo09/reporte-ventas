Attribute VB_Name = "Sistema_Funciones"
Sub FullScreen(ByRef us As Object, flOrigen As Double, flAjuste As Double, ifCondition As Double)
On Error Resume Next
    With us
        .MenuBar.Height = .Height + 4
        .Menu.Height = .MenuBar.Height - 4

        .Paginas.Width = .Width - .MenuBar.Width
        .Paginas.Height = .Height

        .Datos.Width = .Paginas.Width - 24
        .Datos.Height = .Paginas.Height - 132
        
        ' --- Auto ajustar los botones de comando
        If .Width < ifCondition Then
            ' --- Propiedad Top
            .Btn_StyleFilter.Top = 6
            .BtnFiltrar.Top = .Btn_StyleFilter.Top + 16
            .LB_BtnFiltrar.Top = .Btn_StyleFilter.Top + 16
            .BtnVaciar.Top = .Btn_StyleFilter.Top + 16
            .LB_BtnVaciar.Top = .Btn_StyleFilter.Top + 16
            .BtnReporte.Top = .Btn_StyleFilter.Top + 16
            .LB_BtnReporte.Top = .Btn_StyleFilter.Top + 16
            
            ' --- Propiedad Left
            .Btn_StyleFilter.Left = flAjuste
            .BtnFiltrar.Left = .Btn_StyleFilter.Left + 6
            .LB_BtnFiltrar.Left = .Btn_StyleFilter.Left + 6
            .BtnVaciar.Left = .BtnFiltrar.Left + 54
            .LB_BtnVaciar.Left = .LB_BtnFiltrar.Left + 54
            .BtnReporte.Left = .BtnVaciar.Left + 54
            .LB_BtnReporte.Left = .LB_BtnVaciar.Left + 54
        Else
            ' --- Propiedad Top
            .Btn_StyleFilter.Top = 48
            .BtnFiltrar.Top = .Btn_StyleFilter.Top + 16
            .LB_BtnFiltrar.Top = .Btn_StyleFilter.Top + 16
            .BtnVaciar.Top = .Btn_StyleFilter.Top + 16
            .LB_BtnVaciar.Top = .Btn_StyleFilter.Top + 16
            .BtnReporte.Top = .Btn_StyleFilter.Top + 16
            .LB_BtnReporte.Top = .Btn_StyleFilter.Top + 16
            
            ' --- Propiedad Left
            .Btn_StyleFilter.Left = flOrigen
            .BtnFiltrar.Left = .Btn_StyleFilter.Left + 6
            .LB_BtnFiltrar.Left = .Btn_StyleFilter.Left + 6
            .BtnVaciar.Left = .BtnFiltrar.Left + 54
            .LB_BtnVaciar.Left = .LB_BtnFiltrar.Left + 54
            .BtnReporte.Left = .BtnVaciar.Left + 54
            .LB_BtnReporte.Left = .LB_BtnVaciar.Left + 54
        End If
    End With
On Error GoTo 0
End Sub

Function DataCount(Cnn As ADODB.Connection, Tb As String)
    Dim rs As ADODB.Recordset
    Dim SQL As String
    
    Set rs = New ADODB.Recordset
    SQL = "SELECT Codigo_Novedad FROM " & Tb
    
    rs.Open SQL, Cnn, adOpenStatic, adLockReadOnly
    
    If Not rs.EOF Then
        rs.MoveLast
        DataCount = rs.RecordCount
    Else
        DataCount = 0
    End If
    
    rs.Close
    Set rs = Nothing
End Function
Sub RootData() ' --- Funcion para contar la cantidad de registros por modulo la raiz
    Dim arrLB As Variant, arrTB As Variant
    Dim LB As MSForms.Label
    Dim cn As ADODB.Connection
    Dim Tb As String
    Dim i As Integer
    Dim SumNvd As Long
    arrLB = Array("Count_Incapacidades", "Count_Ingresos", "Count_Licencias", "Count_Retiros", "Count_Suspensiones", _
                                "Count_Vacaciones")
    arrTB = Array("TB_Incapacidades", "TB_Ingresos", "TB_Licencias", "TB_Retiros", "TB_Suspensiones", _
                                "TB_Vacaciones")
    SumNvd = 0
    For i = 0 To UBound(arrLB)
        Select Case arrLB(i)
            Case "Count_Incapacidades" '--- Incapacidades
                Call BD_ConectarIncapacidades
                Set cn = Cnn_Incapacidades
            Case "Count_Ingresos" '--- Ingresos
                Call BD_ConectarIngresos
                Set cn = Cnn_Ingresos
            Case "Count_Licencias" '--- Ingresos
                Call BD_ConectarLicencias
                Set cn = Cnn_Licencias
            Case "Count_Retiros" '--- Retiros
                Call BD_ConectarRetiros
                Set cn = Cnn_Retiros
            Case "Count_Suspensiones" '--- Suspensiones
                Call BD_ConectarSuspensiones
                Set cn = Cnn_Suspensiones
            Case "Count_Vacaciones" '--- Vacaciones
                Call BD_ConectarVacaciones
                Set cn = Cnn_Vacaciones
        End Select
        Set LB = Raiz.controls(arrLB(i))
        Tb = arrTB(i)
        SumNvd = SumNvd + DataCount(cn, Tb)
        LB.Caption = DataCount(cn, Tb)
        cn.Close
    Next i
        Raiz.Count_Consolidado.Caption = SumNvd
 End Sub
 
' --- Funcion para la auditoria de movimientos
Function Auditotia_Movimientos(ClaseMov As String, TipoMov As String, nmBD As String, Tb As String, CodNov As String)
    Dim db As New CDataAccess
    
    Call Usuario_Activo
    Dim SQL As String, dtMov As String, clm As String, tpm As String
    Dim rs As ADODB.Recordset
    Dim cmp As Variant, vls As Variant
        
    db.Initialize RedDataBase("BD_Catalogos")
        clm = "'" & ClaseMov & "'"
        tpm = "'" & TipoMov & "'"
        SQL = "SELECT * FROM TBcat_AudTipoMovimiento WHERE Clase_Movimiento = " & clm & " AND Tipo_Movimiento = " & tpm
        Set rs = db.ExecuteSQL(SQL)
        dtMov = rs.Fields("Detalle_Movimiento")
    db.CloseBD
    
    db.Initialize RedDataBase(nmBD)
    db.TableName = Tb
    
    cmp = Array("Detalle_Movimiento", "Fecha_Movimiento", "Usuario_Movimiento", "Nombres_Usuario", "Codigo_Novedad", _
    "Clase_Movimiento", "Tipo_Movimiento")
    
    vls = Array(dtMov, Now, PublicVariants_UsuarioActivo, PublicVariants_NmUsuarioActivo, CodNov, _
    ClaseMov, TipoMov)
    
    db.InsertRecord cmp, vls
    
Set rs = Nothing
db.CloseBD
End Function

Sub Auditotia_Empleados(ByRef tMov As String, _
                                                            ByRef nDoc As String, _
                                                            Optional ByVal clsMov As String = "EMPLEADOS")
    Dim db As New CDataAccess
    
    Call Usuario_Activo
    Dim SQL As String, dtMov As String, clm As String, tpm As String
    Dim rs As ADODB.Recordset
    Dim cmp As Variant, vls As Variant
        
    db.Initialize RedDataBase("BD_Catalogos")
    SQL = "SELECT * FROM TBcat_AudTipoMovimiento WHERE Clase_Movimiento = ? AND Tipo_Movimiento = ?"
        
    Set rs = db.ExecuteSQL(Replace(Replace(SQL, "?", "'" & clsMov & "'", 1, 1), "?", "'" & tMov & "'", 1, 1))
    dtMov = rs.Fields("Detalle_Movimiento")
    db.CloseBD
    
    db.Initialize RedDataBase("BD_Empleados")
    db.TableName = "Auditoria_Empleados"
    
    cmp = Array("Detalle_Movimiento", "Fecha_Movimiento", "Usuario_Movimiento", "Nombres_Usuario", "Numero_Documento", _
    "Clase_Movimiento", "Tipo_Movimiento")
    
    vls = Array(dtMov, Now, PublicVariants_UsuarioActivo, PublicVariants_NmUsuarioActivo, nDoc, _
    clsMov, tMov)
    
    db.InsertRecord cmp, vls
    
Set rs = Nothing
db.CloseBD
End Sub

' --- Funcion para asignar parametros de validacion de permisos
Function ParamPermiso(Mdl As String, Optional ByRef Cat As String, Optional ByRef SubCat As String)

    If Cat = "" Then Cat = "."
    If SubCat = "" Then SubCat = "."
    
    Call BD_ConectarUsuarios
    Call Usuario_Activo

    Set ActivePerm = New clsPermisos
    
    ' --- Parametros de la clase
        ActivePerm.Modulo = Mdl  ' --- Modulo del permito
        ActivePerm.Categoria = Cat   ' --- Categoria del permiso
        ActivePerm.SubCategoria = SubCat   ' --- SubCategoria del permiso
        ActivePerm.Perfil = PublicVariants_PerfilUsuarioActivo ' --- Perfil de Permisos asigano al Usario

End Function
Public Function HexToColor(ByVal HexColor As String) As Long
    
    Dim r As Long
    Dim g As Long
    Dim b As Long
    
    HexColor = Replace(HexColor, "#", "")
    
    r = CLng("&H" & Mid(HexColor, 1, 2))
    g = CLng("&H" & Mid(HexColor, 3, 2))
    b = CLng("&H" & Mid(HexColor, 5, 2))
    
    HexToColor = RGB(r, g, b)


End Function

Public Sub LoadDocNovedades(ByVal idNov As String, _
                                                        ByVal nDoc As String, _
                                                        ByRef lv As MSComctlLib.ListView, _
                                                        Optional ByVal configLv As Boolean = False)

    Dim db As New CDataAccess
    Dim SQL As String, IdCptaSql As String, ext As String, IcoArc As String
    Dim buscar As Variant, fldBuscar As Variant
    Dim dirNov As String
    Dim rs As ADODB.Recordset
    Dim itm As ListItem
    Dim X As Long
    
    db.Initialize RedDataBase("BD_Empleados")
    buscar = Array(nDoc, idNov)
    
    dirNov = CDA_BuscarValores("BD_Empleados", "TB_CarpetasEmpleados", idNov, "Nombre_Carpeta", "ID_Carpeta")
    
    IdCptaSql = "'" & dirNov & "'"
    numdoc = "'" & nDoc & "'"
    
    SQL = "SELECT * FROM TB_DocumentosEmpleados WHERE Numero_Documento = " & numdoc & " AND ID_Carpeta = " & IdCptaSql
    Set rs = db.ExecuteSQL(SQL)
    
    With lv
        .ListItems.Clear
        If configLv Then
            .ColumnHeaders.Clear
            
            For X = 1 To rs.Fields.Count
                .ColumnHeaders.Add , rs.Fields(X - 1).Name, rs.Fields(X - 1).Name, 100
            Next X
            
            .ColumnHeaders("Id").Width = 15
            .ColumnHeaders("Id").Text = Clear
            .ColumnHeaders("Numero_Documento").Width = 0
            .ColumnHeaders("Nombres").Width = 0
            .ColumnHeaders("Nombre_Archivo").Width = 180
            .ColumnHeaders("Fecha_Cargue").Width = 79
            .ColumnHeaders("Tipo_Archivo").Width = 79
            .ColumnHeaders("ID_Carpeta").Width = 0
            .ColumnHeaders("Nombre_Carpeta").Width = 0
            .ColumnHeaders("Ruta_Archivo").Width = 0
            
        End If
        
        If rs.EOF Then
            GoTo Final
        End If
        
        Do Until rs.EOF
            ext = UCase(rs.Fields("Tipo_Archivo"))
            If IconoExiste(DocumentosEmpleados.ListaIconos, ext) Then IcoArc = ext Else IcoArc = "OTRO"

            Set itm = .ListItems.Add(Text:=rs.Fields(0))
            For X = 1 To rs.Fields.Count - 1
                If rs.Fields(X).Name = "Nombre_Archivo" Then
                    itm.ListSubItems.Add Text:=rs.Fields(X), ReportIcon:=IcoArc
                Else
                    itm.ListSubItems.Add Text:=Nz(rs.Fields(X))
                End If
            Next X
            rs.MoveNext
        Loop
    End With

Final:
rs.Close
Set rs = Nothing
db.CloseBD

End Sub
                                                
' --- Funcion para cargar documentos de novedades ---
Public Sub importDocNovedad(ByVal tNov As String, _
                                                            ByVal nDoc As String, _
                                                            ByVal cNov As String, _
                                                            ByVal keyDoc As String, _
                                                            ByVal vF As String, _
                                                            Optional ByVal openFd As Boolean = True, _
                                                            Optional ByVal rtaDoc As String, _
                                                            Optional ByVal Simulation As Boolean = False)

' --- Inicio_Verificar permisos --- '
    Call ParamPermiso(tNov, "DOCUMENTACION")
    If Not ActivePerm.ActivoPermiso("NUEVO DOCUMENTO") Then ' --- Permiso solicitado
        MsgBox "Accion no permitida para el usuario activo.", vbCritical, "Usuario"
        GoTo Salida
    End If
' --- Final_Verificar permisos --- '

' --- Accion
    
    '------------------------------------------
    ' DOCUMENTOS FICHA DE SELECCION
    '------------------------------------------
    
      On Error GoTo ErrHandler

    Dim db As New CDataAccess
    Dim cps As Variant, vls As Variant
    Dim FilePath As String
    Dim fd As FileDialog

    Dim eqDIR As String, nmEmp As String
    Dim rtaBemp As String, rtaBDIR As String, rtaBFn As String, rtaBFnDoc As String, rtaBDocDB As String
    Dim nmDIR As Variant

    Dim docDIR As Boolean
    
    Dim msSimulation As String, nDIR As String

    Dim nmBDoc As String, nmCDoc As String, TipoArchivo As String
    Dim RutaDestino As String, RutaArchivoFinal As String

    mupdateData = False

    ' --- VALIDACIONES INICIALES ---
    If tNov = "" Then Err.Raise 1001, , "Tipo de novedad vacio."
    If nDoc = "" Then Err.Raise 1002, , "Número de documento vacío"
    If vF = "" Then Err.Raise 1003, , "Version de estructrua vacio"
    If keyDoc = "" Then Err.Raise 1004, , "Key del documento vacio"

    eqDIR = CDA_BuscarValores("BD_HaeppyParams", "pm_eqDIR", tNov, "tipo", "id_carpeta")

    Call RedAcCnn

    ' --- OBTENER RUTAS ---
    rtaBemp = CDA_BuscarValores("BD_Empleados", _
                               "TB_SistemaEmpleados", _
                               nDoc, _
                               "Numero_Documento", _
                               "RutaBase_Documentacion")

    If rtaBemp = "Nothing" Then Err.Raise 1005, , "No se encontró ruta base del empleado"

    rtaBDIR = CDA_BuscarValores("BD_Empleados", _
                               "TB_EstructuraCarpetasEmpleados", _
                               Array(eqDIR, vF), _
                               Array("ID_Carpeta", "Version"), _
                               "Ruta_Base", _
                               Array("Nombre_Carpeta"), _
                               nmDIR)

    If rtaBDIR = "Nothing" Then Err.Raise 1006, , "No se encontró estructura de carpeta"

    '---  SELECCIÓN DE ARCHIVO ---
    If openFd Then

        Set fd = Application.FileDialog(msoFileDialogFilePicker)

        With fd
            .Title = "Selecciona un documento"
            .AllowMultiSelect = False
            .Filters.Clear
            .Filters.Add "Archivos PDF", "*.pdf"

            If .Show <> -1 Then GoTo Salida

            FilePath = .SelectedItems(1)
        End With

    Else
        FilePath = rtaDoc
    End If

    If Dir(FilePath) = "" Then Err.Raise 1007, , "El archivo no existe"

    '--- DATOS DEL DOCUMENTO ---
    nmBDoc = keyDoc & "_" & cNov
    TipoArchivo = Mid(Dir(FilePath), InStrRev(Dir(FilePath), ".") + 1)
    nmCDoc = nmBDoc & "." & TipoArchivo

    nmEmp = CDA_BuscarValores("BD_Empleados", _
                             "TB_CarpetasEmpleados", _
                             nDoc, _
                             "Numero_Documento", _
                             "Nombres")

    If nmEmp = "Nothing" Then Err.Raise 1008, , "No se encontró nombre del empleado"

    '--- RUTAS FINALES ---

    rtaFn = RedAcceso & rtaBemp & rtaBDIR & "\" & cNov
    RutaArchivoFinal = RutaDestino & "\" & nmCDoc
    rtaBDocDB = rtaBDIR & "\" & cNov & "\" & nmCDoc
    rtaBFnDoc = rtaFn & "\" & nmCDoc

    '--- VALIDAR DUPLICADO EN BD ---
    Dim existe As Variant

    existe = CDA_BuscarValores("BD_Empleados", _
                              "TB_DocumentosEmpleados", _
                              Array(nDoc, nmBDoc, cNov), _
                              Array("Numero_Documento", "Nombre_Archivo", "ID_Carpeta"), _
                              "Numero_Documento")

    If existe <> "Nothing" Then
        Err.Raise 1009, , "El documento ya está registrado en la base de datos"
    End If

    '--- CREAR CARPETA SI NO EXISTE ---
    docDIR = False
    If Dir(rtaFn, vbDirectory) = "" Then
            If Not Simulation Then
                NewFolder eqDIR, nDoc, nmEmp, RedAcceso & rtaBemp, False, cNov, True, False, False, nDIR
                docDIR = True
            Else
                NewFolder eqDIR, nDoc, nmEmp, RedAcceso & rtaBemp, False, cNov, True, False, False, nDIR, True
            End If
    Else
        nDIR = CDA_BuscarValores("BD_Empleados", _
                               "TB_CarpetasEmpleados", _
                               cNov, _
                               "Nombre_Carpeta", _
                               "ID_Carpeta")
    End If

    '---  VALIDAR DUPLICADO FÍSICO ---
    If Dir(rtaBFnDoc) <> "" Then
        Err.Raise 1010, , "El archivo ya existe en la carpeta destino"
    End If

    '--- COPIAR ARCHIVO ---
    If Not Simulation Then
        FileCopy FilePath, rtaBFnDoc
    Else
        MsgBox "Simulación: Archivo copiado a: " & rtaBFnDoc, vbInformation, "Usuario"
    End If

    ' --- INSERT BD ---
    db.Initialize RedDataBase("BD_Empleados")
    db.TableName = "TB_DocumentosEmpleados"

        cps = Array("Numero_Documento", "Nombres", "Nombre_Archivo", "Fecha_Cargue", "Tipo_Archivo", "ID_Carpeta", "Nombre_Carpeta", "Ruta_Archivo")
        vls = Array(nDoc, nmEmp, nmBDoc, Now, TipoArchivo, nDIR, nmDIR(0), rtaBDocDB)

    If Not Simulation Then
        db.InsertRecord cps, vls
        Auditotia_Movimientos "GESTION_DOCUMENTAL", "NUEVO", "BD_Retiros", "Auditoria_Retiros", cNov
    Else
        For i = 0 To 7
            msSimulation = msSimulation & vbCrLf & cps(i) & " | " & vls(i)
        Next i
        MsgBox "Simulacion insertar datos del documento: " & msSimulation, vbInformation, "Usuario"
    End If


Salida:
    
    On Error Resume Next
    db.CloseBD
    On Error GoTo 0
    
    Exit Sub

ErrHandler:

    MsgBox "Error en ImportDocumet: " & Err.Description, vbCritical
    Resume Salida

End Sub
Function isOpenForm(nmForm As String) As Boolean
    Dim frm As Object
    For Each frm In VBA.UserForms
        If frm.Name = nmForm Then
            isOpenForm = True
            Exit Function
        End If
    Next frm
    isOpenForm = False
End Function

Public Sub validEmptyReg(ByRef controls As Variant, Optional ByVal confirmar As Boolean = True)
    Dim ctrl As Control, ctrlPint As Control
    Dim esValido As Boolean
    Dim i As Long
    
    PublicVariants_ContadorUniversal = 0
    esValido = True

    For i = LBound(controls, 1) To UBound(controls, 1)
        
        Set ctrl = controls(i)(0)
        Set ctrlPint = controls(i)(1)
        
        Select Case TypeName(ctrl)
            Case "TextBox", "ComboBox"
                If Trim(ctrl.Value & "") = "" Then
                    esValido = False
                    PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
                    ErrorPint ctrlPint
                Else
                    ErrorPint ctrlPint, True
                End If
        End Select
    Next i
    
    If confirmar Then _
        If PublicVariants_ContadorUniversal > 0 Then MsgBox "Existen " & PublicVariants_ContadorUniversal & " campo (s) vacio (s).", vbExclamation, "Usuario"
    
End Sub

Sub ErrorPint(ByRef ctrl As Control, _
                            Optional ByVal clean As Boolean = False)
    If clean Then ctrl.ForeColor = vbBlack Else ctrl.ForeColor = vbRed
End Sub

