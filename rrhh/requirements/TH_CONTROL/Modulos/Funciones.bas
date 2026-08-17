Attribute VB_Name = "Funciones"
Function Funcion_DateBox(ByRef vl As Variant, Optional cancelEx As Boolean) As Variant

If vl <> "" Then
    If IsDate(vl) Then
        Funcion_DateBox = Format(vl, "dd/mm/yyyy")
        cancelEx = False
    Else
        MsgBox " Por favor, ingrese una fecha valida.", vbExclamation
        cancelEx = True
    End If
End If

End Function

Function Funcion_Look(buscar As Variant, cn As ADODB.Connection, FieldBuscar As String, FieldTraer As String, Tb As String) As Variant
Dim rs As ADODB.Recordset
Dim SQL As String

SQL = "SELECT " & FieldTraer & " FROM " & Tb & " WHERE " & FieldBuscar & " =  " & buscar
    
Set rs = New ADODB.Recordset
rs.Open SQL, cn, adOpenStatic, adLockReadOnly

If Not rs.EOF Then Funcion_Look = rs.Fields(0).Value Else Funcion_Look = "Sin Registros"

rs.Close
Set rs = Nothing
End Function

'--------------------------------------------------------------------'
' Función para filtrar un Recordset y cargarlo a un ListView
'--------------------------------------------------------------------'
Public Function Nz(ByVal valor As Variant, Optional ByVal ValorSiNull As Variant = "") As Variant
    If IsNull(valor) Or IsEmpty(valor) Then
        Nz = ValorSiNull
    Else
        Nz = valor
    End If
End Function
Public Sub FiltrarRecordsetEnListView( _
    ByRef rs As ADODB.Recordset, _
    ByRef lv As ListView, _
    Optional ByRef camposBusqueda As Variant, _
    Optional ByRef valoresBusqueda As Variant, _
    Optional CoincidenciaExacta As Boolean = False, _
    Optional ByVal FechaIn As Variant, _
    Optional ByVal FechaFn As Variant, _
    Optional ByVal CampoFecha As String = "" _
 )

    Dim i As Long, j As Long
    Dim itm As ListItem
    Dim LsC As Long
    Dim Match As Boolean
    Dim FechaCal As Date
    
    PublicVariants_ContadorUniversal = 0
    
    If rs.EOF Then Exit Sub

    ' Validar que CamposBusqueda y ValoresBusqueda sean del mismo tamaño
    If Not IsMissing(camposBusqueda) Then
        If UBound(camposBusqueda) <> UBound(valoresBusqueda) Then
            MsgBox "Los campos de búsqueda y valores deben tener la misma cantidad de elementos.", vbExclamation
            Exit Sub
        End If
    End If

    LsC = rs.Fields.Count

    ' Limpiar ListView
    lv.ListItems.Clear

    rs.MoveFirst
    Do While Not rs.EOF
        Match = True

        ' Aplicar filtros si se enviaron
        If Not IsMissing(camposBusqueda) Then
            For i = LBound(camposBusqueda) To UBound(camposBusqueda)
                If Trim(valoresBusqueda(i)) <> "" Then
                    If CoincidenciaExacta Then
                        If Trim(rs.Fields(camposBusqueda(i)).Value) <> Trim(valoresBusqueda(i)) Then
                            Match = False
                            Exit For
                        End If
                    Else
                        If InStr(1, rs.Fields(camposBusqueda(i)).Value, valoresBusqueda(i), vbTextCompare) = 0 Then
                            Match = False
                            Exit For
                        End If
                    End If
                End If
            Next i
        End If
            
        If Not CampoFecha = "" Then
            If IsDate(rs.Fields(CampoFecha).Value) Then FechaCal = CDate(Format(rs.Fields(CampoFecha).Value, "dd/mm/yyyy"))
            If FechaIn <> "" And Not FechaIn <= FechaCal Then Match = False
            If FechaFn <> "" And Not FechaFn >= FechaCal Then Match = False
        End If

        ' Si pasa los filtros, agregar al ListView
        If Match Then
            PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
            Set itm = lv.ListItems.Add(Text:=Nz(rs.Fields(0).Value, ""))
            For j = 2 To LsC
                itm.ListSubItems.Add Text:=Nz(rs.Fields(j - 1).Value, "")
            Next j
        End If

        rs.MoveNext
    Loop
    
End Sub

'--------------------------------------
' Funciones de formato númerico
'--------------------------------------

Function Funcion_FormatConta(ByVal valor As Variant) As String
    Funcion_FormatConta = Format(valor, "$ #,##0;[Red]-#,##0")
End Function

Function Funcion_FormatGeneral(ByVal ValorFormateado As String) As Long
    Dim Limpio As String
    Limpio = Replace(ValorFormateado, ".", "") ' Elimina separadores de miles
    Limpio = Replace(Limpio, " ", "") ' Elimina espacios
    Limpio = Replace(Limpio, "-", "") ' Elimina guiones de formato contable

    If IsNumeric(Limpio) Then
        Funcion_FormatGeneral = CDbl(Limpio)
    Else
        Funcion_FormatGeneral = 0
    End If
End Function
Function Funcion_ValidNumConta(ByVal vl As Variant) As String
    vl = Validacion_SoloNumero(vl)
    On Error GoTo Error
    If vl <> "" Then Funcion_ValidNumConta = Funcion_FormatConta(vl) Else Funcion_ValidNumConta = vl
    Exit Function
Error:
    Funcion_ValidNumConta = ""
End Function

'--------------------------------------
' Funcion de Reporte
'--------------------------------------

Public Function LvReport(lv As MSComctlLib.ListView)
    Dim wb As Workbook, ws As Worksheet
    Dim i As Long, j As Long
    Dim Fila As Long
    Dim Hoy As String
    Dim CarpetaDescargas As String
    Dim RutaGuardar As Variant
    Dim Resp As VbMsgBoxResult
    
    Application.ScreenUpdating = False
    
    ' Crear libro y hoja
    Set wb = Workbooks.Add
    Set ws = wb.Sheets(1)
    
    ' Nombre de la hoja
    Hoy = Format(Date, "yyyymmdd")
    On Error Resume Next
    ws.Name = "Nv_" & Hoy
    On Error GoTo 0
    
    ' Encabezados desde los ColumnHeaders del ListView
    For i = 1 To lv.ColumnHeaders.Count
        With ws.Cells(1, i)
            .Value = lv.ColumnHeaders(i).Text
            .Font.Bold = True
            .Interior.Color = RGB(45, 70, 97)  ' #2D4661
            .Font.Color = vbWhite
            .HorizontalAlignment = xlLeft
            .Borders.Color = vbWhite
        End With
    Next i
    
    ' Llenar datos desde los Items del ListView
    Fila = 2
    For i = 1 To lv.ListItems.Count
        ' Primer valor (ListItem principal)
        
        ws.Cells(Fila, 1).Value = lv.ListItems(i).Text
        ws.Cells(Fila, 1).HorizontalAlignment = xlLeft
        
        ' SubItems
        For j = 1 To lv.ColumnHeaders.Count - 1
            If IsDate(lv.ListItems(i).SubItems(j)) Then
                ws.Cells(Fila, j + 1).Value = CDate(lv.ListItems(i).SubItems(j))
            Else
                ws.Cells(Fila, j + 1).Value = lv.ListItems(i).SubItems(j)
            End If
            ws.Cells(Fila, j + 1).HorizontalAlignment = xlLeft
        Next j
        
        Fila = Fila + 1
    Next i
    
    ' Quitar líneas de cuadrícula
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    
    ' Ajustar columnas
    ws.Columns.AutoFit
    
    ' Preguntar método de guardado
    Resp = MsgBox("¿Desea guardar el reporte automáticamente en DESCARGAS?" & vbCrLf & _
                  "Si = Guardar en Descargas" & vbCrLf & _
                  "No = Elegir ruta manualmente", vbYesNoCancel + vbQuestion, "Guardar Reporte")
    
    If Resp = vbYes Then
        ' Guardado automático en Descargas
        CarpetaDescargas = Environ("USERPROFILE") & "\Downloads\"
        RutaGuardar = CarpetaDescargas & "Report_" & Format(Now, "yyyymmdd_HHMMSS") & ".xlsx"
        wb.SaveAs FileName:=RutaGuardar, FileFormat:=xlOpenXMLWorkbook
    ElseIf Resp = vbNo Then
        ' Guardado manual
        RutaGuardar = Application.GetSaveAsFilename( _
                        InitialFileName:="Report_" & Format(Now, "yyyymmdd_HHMMSS") & ".xlsx", _
                        FileFilter:="Excel Files (*.xlsx), *.xlsx")
        If RutaGuardar <> "False" Then
            wb.SaveAs FileName:=RutaGuardar, FileFormat:=xlOpenXMLWorkbook
        End If
    Else
        ' Cancelar
        wb.Activate
        Application.ScreenUpdating = True
        MsgBox "El guardado fue cancelado. El archivo permanece abierto.", vbExclamation
        Exit Function
    End If
    
    ' Mantener libro abierto
    wb.Activate
    
    Application.ScreenUpdating = True
    MsgBox "Reporte generado correctamente." & vbCrLf & "Ruta: " & RutaGuardar, vbInformation
    
End Function

'---------------------------------------------------------
'   FUNCIÓN GENÉRICA PARA CARGAR DATOS DEL RECORDSET
'---------------------------------------------------------
'   rs            ? Recordset con los datos del empleado
'   Contenedor    ? Un Frame o una Página de MultiPage
'---------------------------------------------------------
'   Recorre todos los campos del rs; si existe un control
'   con el mismo nombre, le asigna su valor.
'
'   Si no existe, lo registra y muestra un mensaje al final.
'---------------------------------------------------------

Public Sub CargarDatosEnContenedor(ByVal rs As Object, _
                                                                                        ByVal contenedor As Object, _
                                                                                        Optional ByVal ErrAlert As Boolean = False, _
                                                                                        Optional ByVal ProperText As Boolean = False)

    On Error GoTo ControlErrores

    Dim fld As Object                ' Campo del recordset
    Dim ctrl As MSForms.Control      ' Control en el contenedor
    Dim ListaFaltantes As String     ' Campos sin control
    Dim existe As Boolean
    Dim valor As Variant
    
    If rs Is Nothing Then Exit Sub
    If rs.EOF Then Exit Sub
    
    rs.MoveFirst
    
    '---------------------------
    ' RECORRER TODOS LOS CAMPOS
    '---------------------------
    For Each fld In rs.Fields
        
        existe = False
        If ProperText Then valor = Application.WorksheetFunction.Proper(Nz(fld.Value)) Else valor = Nz(fld.Value) ' Usa función Nz personalizada

        '---------------------------
        ' BUSCAR CONTROL COINCIDENTE
        '---------------------------
        For Each ctrl In contenedor.controls
            If LCase(ctrl.Name) = LCase(fld.Name) Then
                existe = True
                Select Case TypeName(ctrl)
                    
                    Case "TextBox"
                        ctrl.Value = valor
                    
                    Case "ComboBox"
                        ctrl.Value = valor
                    
                    Case "CheckBox"
                        ctrl.Value = CBool(IIf(valor = "" Or IsNull(valor), False, valor))
                    
                    Case "OptionButton"
                        ctrl.Value = CBool(IIf(valor = "" Or IsNull(valor), False, valor))
                    
                End Select
                
                Exit For
            End If
        Next ctrl
        
        '---------------------------
        ' SI EL CONTROL NO EXISTE
        '---------------------------
        If Not existe Then
            ListaFaltantes = ListaFaltantes & vbCrLf & " - " & fld.Name
        End If
    
    Next fld
    
    '---------------------------
    ' ADVERTENCIA FINAL
    '---------------------------
   If ErrAlert Then
        If ListaFaltantes <> "" Then
            MsgBox "Los siguientes campos NO tienen control en la ficha:" & vbCrLf & ListaFaltantes, _
                   vbExclamation, "Campos sin Control"
        End If
    End If

    Exit Sub

'---------------------------
' CONTROL DE ERRORES
'---------------------------
ControlErrores:
    MsgBox "Error al cargar datos en la ficha:" & vbCrLf & _
           Err.Number & " - " & Err.Description, vbCritical, "Error"
End Sub


' -------------------------------------------------------------
' Procedimiento para cargar iconos
'--------------------------------------------------------------
 
Public Sub CargarIconosDesdeRuta( _
    ByRef imgList As MSComctlLib.ImageList, _
    ByVal RutaBase As String, _
    ByVal ancho As Integer, _
    ByVal alto As Integer, _
    Optional ByVal Extension As String = ".png")

    Dim archivo As String
    Dim RutaCompleta As String
    Dim clave As String

    On Error GoTo ErrHandler

    '---------------------------------------
    ' Configuración ImageList
    '---------------------------------------
    With imgList
        .ImageWidth = ancho
        .ImageHeight = alto
        .ListImages.Clear
    End With

    '---------------------------------------
    ' Recorrer archivos de la carpeta
    '---------------------------------------
    archivo = Dir(RutaBase & "*" & Extension)

    Do While archivo <> ""

        RutaCompleta = RutaBase & archivo
        clave = UCase(Replace(archivo, Extension, ""))
        
        imgList.ListImages.Add _
            Key:=clave, _
            Picture:=LoadPicture(RutaCompleta)

        archivo = Dir
    Loop

    Exit Sub

ErrHandler:
    MsgBox "Error cargando iconos:" & vbCrLf & _
           Err.Description, vbCritical, "ImageList"
End Sub
Public Function IconoExiste(img As MSComctlLib.ImageList, Key As String) As Boolean
    Dim tmp As MSComctlLib.ListImage
    
    On Error Resume Next
    Set tmp = img.ListImages(Key)
    IconoExiste = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

'----------------------------------------------
' Funciones adaptadas a CDataAcess
'----------------------------------------------
Public Function CDA_BuscarValores(nmBD As String, nmTB As String, _
buscar As Variant, flBuscar As Variant, flTraer As String, _
Optional CamposExtras As Variant, Optional ByRef ValoresExtras As Variant) As Variant

    Dim db As New CDataAccess
    Dim rs As ADODB.Recordset
    
    Dim SQL As String
    Dim whereSQL As String
    Dim camposSQL As String
    
    Dim i As Long
    
    db.Initialize RedDataBase(nmBD)

    '-----------------------------------------
    ' CASO 1: Búsqueda simple (compatibilidad)
    '-----------------------------------------
    
    If Not IsArray(buscar) Then
        
        db.TableName = nmTB
        Set rs = db.SelectQuery(flBuscar, buscar)
        
    Else
    
    '-----------------------------------------
    ' CASO 2: Búsqueda múltiple
    '-----------------------------------------
    
        If Not IsArray(flBuscar) Then
            Err.Raise vbObjectError + 1000, , "flBuscar debe ser array cuando Buscar es array"
        End If
        
        If UBound(buscar) <> UBound(flBuscar) Then
            Err.Raise vbObjectError + 1001, , "Buscar y flBuscar deben tener la misma cantidad de elementos"
        End If
        
        ' Construir WHERE dinámico
        For i = LBound(buscar) To UBound(buscar)
            
            If i > LBound(buscar) Then
                whereSQL = whereSQL & " AND "
            End If
            
            whereSQL = whereSQL & flBuscar(i) & " = '" & buscar(i) & "'"
            
        Next i
        
        ' Campos a traer
        camposSQL = flTraer
        
        If IsArray(CamposExtras) Then
            
            For i = LBound(CamposExtras) To UBound(CamposExtras)
                camposSQL = camposSQL & ", " & CamposExtras(i)
            Next i
            
        End If
        
        SQL = "SELECT " & camposSQL & " FROM " & nmTB & " WHERE " & whereSQL
        
        Set rs = db.ExecuteSQL(SQL)
        
    End If
    
    
    '-----------------------------------------
    ' Procesar resultado
    '-----------------------------------------
    
    If Not rs.EOF Then
        
        CDA_BuscarValores = rs.Fields(flTraer)
        
        ' Campos adicionales
        If IsArray(CamposExtras) Then
            
            Dim arrExtras() As Variant
            
            ReDim arrExtras(LBound(CamposExtras) To UBound(CamposExtras))
            
            For i = LBound(CamposExtras) To UBound(CamposExtras)
                arrExtras(i) = rs.Fields(CamposExtras(i)).Value
            Next i
            
            ValoresExtras = arrExtras
            
        End If
        
    Else
    
        CDA_BuscarValores = "Nothing"
        
    End If

End Function

Public Function CDA_BuscarValores_V1(nmBD As String, nmTB As String, _
buscar As String, flBuscar As String, flTraer As String) As Variant
    Dim db As New CDataAccess
    Dim rs As ADODB.Recordset
    db.Initialize RedDataBase(nmBD)
    db.TableName = nmTB
    Set rs = db.SelectQuery(flBuscar, buscar)
    If Not rs.EOF Then CDA_BuscarValores_V1 = rs.Fields(flTraer) Else CDA_BuscarValores = "Nothing"
End Function

'----------------------------------------------
' Funcionales para formularios
'----------------------------------------------

' --- Validar campos obligatorios ---
Public Function validStep(ByRef contenedor As Object) As Integer
    Dim ctrl As Control
    Dim esValido As Boolean

    PublicVariants_ContadorUniversal = 0
    esValido = True

    For Each ctrl In contenedor.controls
        Select Case TypeName(ctrl)
            Case "TextBox", "ComboBox"
                If ctrl.Tag = "REQ" Then
                    If Trim(ctrl.Value & "") = "" Then
                        esValido = False
                        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
                        PintarError ctrl
                    Else
                        LimpiarError ctrl
                    End If
                End If
        End Select
    Next ctrl

    If esValido Then
        validStep = 1
    Else
        validStep = 0
    End If
End Function

Public Function Editables(ByRef contenedor As Object, Optional ByVal Pintar As Boolean = True)
    Dim ctrl As Control
    For Each ctrl In contenedor.controls
        Select Case TypeName(ctrl)
            Case "TextBox", "ComboBox"
                If ctrl.Tag = "REQ" Then
                     If Pintar Then PintarError ctrl Else LimpiarError ctrl
                End If
        End Select
    Next ctrl
End Function

Public Sub PintarError(ByRef ctrl As Control)
    ctrl.BackColor = RGB(250, 248, 220)
End Sub
Private Sub LimpiarError(ByRef ctrl As Control)
    ctrl.BackColor = vbWhite
End Sub

Public Sub BloquearControles(ByRef contenedor As Object, _
                             Optional ByVal bloquear As Boolean = True)
    
    Dim ctrl As Control
    For Each ctrl In contenedor.controls
        If ctrl.Tag <> "LOC" Then
            Select Case TypeName(ctrl)
                Case "TextBox"
                    ctrl.Locked = bloquear
                Case "ComboBox", "CommandButton", "CheckBox", _
                     "OptionButton", "ListBox"
                    ctrl.Enabled = Not bloquear
            End Select
        End If
    Next ctrl
End Sub

' --- Cargar Valores a combobox ---
Public Sub CargarComboBox( _
    ByRef cmb As MSForms.ComboBox, _
    ByVal nmData As String, _
    ByVal nmTable As String, _
    ByVal field As String, _
    Optional ByVal filtros As Object = Nothing, _
    Optional ByVal AddEmptyItem As Boolean = True _
)

    Dim db As CDataAccess
    Dim rs As ADODB.Recordset
    Dim SQL As String
    
    Set db = New CDataAccess
    db.Initialize RedDataBase(nmData)
    
    ' SQL base
    SQL = "SELECT " & field & _
          " FROM " & nmTable
    
    ' Aplica filtros si existen
    If Not filtros Is Nothing Then
        SQL = SQL & BuildWhereClause(filtros)
    End If
    
    ' Orden recomendado para ComboBox
    SQL = SQL & " ORDER BY " & field
    
    Set rs = db.ExecuteSQL(SQL)
    
    ' Limpia ComboBox
    cmb.Clear
    
    ' Item vacío inicial
    If AddEmptyItem Then
        cmb.AddItem ""
    End If
    
    ' Carga datos
    If Not rs.EOF Then
        Do While Not rs.EOF
            cmb.AddItem rs.Fields(0).Value
            rs.MoveNext
        Loop
    End If

ExitClean:
    If Not rs Is Nothing Then
        If rs.State = adStateOpen Then rs.Close
    End If
    
    Set rs = Nothing
    db.CloseBD
    Set db = Nothing

End Sub
Private Function BuildWhereClause(ByVal filtros As Object) As String
    Dim k As Variant
    Dim whereSQL As String
    
    whereSQL = " WHERE 1 = 1"
    
    For Each k In filtros.Keys
        Select Case VarType(filtros(k))
            Case vbString
                whereSQL = whereSQL & _
                           " AND " & k & " = '" & Replace(filtros(k), "'", "''") & "'"
            Case vbDate
                whereSQL = whereSQL & _
                           " AND " & k & " = #" & Format(filtros(k), "yyyy-mm-dd") & "#"
            Case Else ' Numéricos, Boolean
                whereSQL = whereSQL & _
                           " AND " & k & " = " & filtros(k)
        End Select
    Next k
    
    BuildWhereClause = whereSQL

End Function

Public Function NormalizarDireccionDIAN(ByVal Direccion As String) As String
    
    Dim partes() As String
    Dim tipoVia As String
    Dim abrevVia As String
    Dim resultado As String
    Dim i As Long
    
    Direccion = Trim(UCase(Direccion))
    
    If Len(Direccion) = 0 Then
        NormalizarDireccionDIAN = ""
        Exit Function
    End If
    
    ' Limpieza básica
    Direccion = Replace(Direccion, "#", " ")
    Direccion = Replace(Direccion, "-", " ")
    Direccion = Replace(Direccion, ".", " ")
    Direccion = Application.WorksheetFunction.Trim(Direccion)
    
    partes = Split(Direccion, " ")
    
    ' Detectar tipo de vía (primer elemento)
    tipoVia = partes(0)
    abrevVia = ObtenerAbreviaturaDIAN(tipoVia)
    
    If abrevVia = "" Then
        ' Si no reconoce la vía, devuelve dirección limpia
        NormalizarDireccionDIAN = Direccion
        Exit Function
    End If
    
    ' Construcción normalizada
    resultado = abrevVia
    
    For i = 1 To UBound(partes)
        If IsNumeric(partes(i)) Then
            resultado = resultado & " " & partes(i)
        End If
    Next i
    
    NormalizarDireccionDIAN = Application.WorksheetFunction.Trim(resultado)

End Function

Private Function ObtenerAbreviaturaDIAN(ByVal AliasVia As String) As String
    
    Dim db As CDataAccess
    Dim rs As ADODB.Recordset
    Dim SQL As String
    
    Set db = New CDataAccess
    db.Initialize RedDataBase("BD_Catalogos")
    
    SQL = "SELECT Abreviatura " & _
          "FROM TBcat_DireccionDIAN " & _
          "WHERE Alias = '" & Replace(AliasVia, "'", "''") & "' " & _
          "AND Activo = True"
    
    Set rs = db.ExecuteSQL(SQL)
    
    If Not rs.EOF Then
        ObtenerAbreviaturaDIAN = rs.Fields(0).Value
    Else
        ObtenerAbreviaturaDIAN = ""
    End If
    
    If rs.State = adStateOpen Then rs.Close
    db.CloseBD
    
    Set rs = Nothing
    Set db = Nothing

End Function


Public Function CollectionToArray(ByVal col As Collection) As Variant
    
    Dim arr() As Variant
    Dim i As Long
    
    If col Is Nothing Then
        CollectionToArray = Empty
        Exit Function
    End If
    
    If col.Count = 0 Then
        CollectionToArray = Empty
        Exit Function
    End If
    
    ReDim arr(0 To col.Count - 1)
    
    For i = 1 To col.Count
        arr(i - 1) = col(i)
    Next i
    
    CollectionToArray = arr
    
End Function
Public Function NormalizarValorBD(ByVal v As Variant) As Variant
    If IsNull(v) Then
        NormalizarValorBD = Null
        Exit Function
    End If
    If VarType(v) = vbString Then
        If Trim(v) = "" Then
            NormalizarValorBD = Null
            Exit Function
        End If
    End If
    NormalizarValorBD = v
End Function


