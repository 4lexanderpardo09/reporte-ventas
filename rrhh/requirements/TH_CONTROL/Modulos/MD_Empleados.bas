Attribute VB_Name = "MD_Empleados"
'-----------------------------------------------------
' --- Procedimientos de la Ficha del Empleado
'-----------------------------------------------------

' --- Procedimiento para cargar los datos del empleado a la Ficha
Sub DataListEmpleado(ByRef numdoc As String)

    Dim db As New CDataAccess
    Dim rs As ADODB.Recordset
    Dim config As Variant
    Dim i As Long
    Dim TableName As String
    Dim pageName As String
    
    db.Initialize RedDataBase("BD_Empleados")
    
    '==============================
    ' CONFIGURACIÓN DINÁMICA
    '==============================
    
    config = Array( _
        Array("TB_BasicosEmpleados", "Basicos"), _
        Array("TB_ContactoEmpleados", "Contacto"), _
        Array("TB_ContratosEmpleados", "Contrato"), _
        Array("TB_AfiliacionEmpleados", "Afiliacion"), _
        Array("TB_PagoEmpleados", "Pago"), _
        Array("TB_SistemaEmpleados", "Sistema") _
    )
    
    For i = LBound(config) To UBound(config)
        
        TableName = config(i)(0)
        pageName = config(i)(1)
        
        db.TableName = TableName
        Set rs = db.SelectQuery("Numero_Documento", numdoc)
        
        ' Validación solo para la tabla principal
        If i = 0 Then
            If rs.EOF Then
                MsgBox "El empleado no existe.", vbExclamation, "Usuario"
                GoTo ExitClean
            End If
        End If
        
        If Not rs.EOF Then
            Call CargarDatosEnContenedor(rs, _
                 FichaEmpleado.Paginas.Pages(pageName), False)
        End If
        
        '==============================
        ' CAMPOS ESPECIALES
        '==============================
        
        If TableName = "TB_BasicosEmpleados" Then
            
            FichaEmpleado.Numero_Documento = rs.Fields("Numero_Documento")
            FichaEmpleado.Nombres = _
                Application.WorksheetFunction.Proper(rs.Fields("Nombres"))
            FichaEmpleado.Notas = Nz(rs.Fields("Notas"))
                
        End If
        
        If TableName = "TB_ContratosEmpleados" Then
            
            FichaEmpleado.CargoRapido = _
                Application.WorksheetFunction.Proper(rs.Fields("Cargo"))
                
        End If
        
        rs.Close
        
    Next i

ExitClean:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    db.CloseBD

End Sub
' --- Procedimiento para modificar los datos del empleado
Public Sub SaveRealReg(ByRef nDoc As String, _
                      ByRef cpos As Variant, _
                      ByRef mpg As MSForms.MultiPage, _
                      Optional ByRef paramCpos As Variant)

    On Error GoTo ErrHandler
    
    Dim db As New CDataAccess
    Dim rs As ADODB.Recordset
    
    Dim dictCampos As Object
    Dim dictValores As Object
    
    Dim ctrl As Control
    Dim i As Long
    Dim pageName As String
    Dim TableName As String
    
    Dim arrFields As Variant
    Dim arrValues As Variant
    
    Dim existe As Boolean
    
    '------------------------------------
    ' Inicialización
    '------------------------------------
    db.Initialize RedDataBase("BD_Empleados")
    
    Set dictCampos = CreateObject("Scripting.Dictionary")
    Set dictValores = CreateObject("Scripting.Dictionary")
    
    '------------------------------------
    ' 1. Recorrer páginas y agrupar por tabla
    '------------------------------------
    For i = LBound(cpos) To UBound(cpos)
        
        pageName = cpos(i)(0)
        TableName = cpos(i)(1)
        
        If Not dictCampos.Exists(TableName) Then
            dictCampos.Add TableName, New Collection
            dictValores.Add TableName, New Collection
        End If
        
        For Each ctrl In mpg.Pages(pageName).controls
            
            Select Case TypeName(ctrl)
                
                Case "TextBox", "ComboBox"
                    
                    If ctrl.Tag <> "NO_DB" Then
                        dictCampos(TableName).Add ctrl.Name
                        dictValores(TableName).Add NormalizarValorBD(Trim(ctrl.Value))
                    End If
    
                
            End Select
            
        Next ctrl
        
    Next i
    
    '------------------------------------
    ' 2. Agregar parámetros POR TABLA
    '------------------------------------
    If Not IsMissing(paramCpos) Then
        
        Dim tblParam As String
        Dim pmField As String
        Dim pmValue As Variant
        
        For i = LBound(paramCpos) To UBound(paramCpos)
            
            tblParam = paramCpos(i)(0)
            pmField = paramCpos(i)(1)
            pmValue = paramCpos(i)(2)
            
            If dictCampos.Exists(tblParam) Then
                
                dictCampos(tblParam).Add pmField
                
                If VarType(pmValue) = vbString Then
                    dictValores(tblParam).Add NormalizarValorBD(Trim(pmValue))
                Else
                    dictValores(tblParam).Add pmValue
                End If
                
            End If
            
        Next i
        
    End If
    
    '------------------------------------
    ' 3. INSERT / UPDATE por tabla
    '------------------------------------
    Dim tbl As Variant
    
    For Each tbl In dictCampos.Keys
        
        db.TableName = tbl
        
        Set rs = db.SelectQuery("Numero_Documento", nDoc)
        existe = Not rs.EOF
        rs.Close
        
        arrFields = CollectionToArray(dictCampos(tbl))
        arrValues = CollectionToArray(dictValores(tbl))
        
        If existe Then
            db.UpdateRecord arrFields, arrValues, "Numero_Documento", nDoc
        Else
            db.InsertRecord arrFields, arrValues
        End If
        
    Next tbl
    
    Auditotia_Empleados "MODIFICAR", nDoc, "EMPLEADOS"
    
    MsgBox "Datos guardados correctamente.", vbInformation, "Usuario"

CleanExit:
    
    Set dictCampos = Nothing
    Set dictValores = Nothing
    
    db.CloseBD
    Exit Sub

ErrHandler:
    
    MsgBox "Error en SaveRealReg: " & Err.Description, vbCritical
    Resume CleanExit

End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************

'-------------------------------------------------------------------
' --- Procedimientos de la Documentación de Empleados
'-------------------------------------------------------------------

Public Sub CargarEstructuraCarpetas(ByVal numdoc As String)

    On Error GoTo ErrHandler

    Dim db As New CDataAccess
    Dim rs As ADODB.Recordset
    Dim SQL As String

    Dim IDCarpeta As String
    Dim idPadre As String
    Dim Nombre As String

    ' --- Inicializar
    db.Initialize RedDataBase("BD_Empleados")
    db.TableName = "TB_CarpetasEmpleados"

    ' --- Consulta ordenada jerárquicamente
    SQL = "SELECT ID_Carpeta, Nombre_Carpeta, ID_Padre FROM TB_CarpetasEmpleados " & _
          "WHERE Numero_Documento = ? ORDER BY Nivel  ASC"

    Set rs = db.ExecuteSQL(Replace(SQL, "?", "'" & numdoc & "'"))

    ' --- Limpiar Menu
    With DocumentosEmpleados.Menu
        .Nodes.Clear
    End With

    ' --- Cargar carpetas
    Do While Not rs.EOF
        IDCarpeta = rs.Fields("ID_Carpeta").Value
        idPadre = rs.Fields("ID_Padre").Value
        Nombre = rs.Fields("Nombre_Carpeta").Value

        If idPadre = "." Or idPadre = "" Then
            DocumentosEmpleados.Menu.Nodes.Add , , IDCarpeta, Nombre
        Else
            If NodeExists(DocumentosEmpleados.Menu, idPadre) Then
                DocumentosEmpleados.Menu.Nodes.Add _
                    idPadre, tvwChild, IDCarpeta, Nombre
            Else
                DocumentosEmpleados.Menu.Nodes.Add , , IDCarpeta, Nombre
            End If
        End If

        rs.MoveNext
    Loop

Salida:
    If Not rs Is Nothing Then
        If rs.State = adStateOpen Then rs.Close
    End If
    Set rs = Nothing
    db.CloseBD
    Exit Sub

ErrHandler:
    MsgBox "Error (" & Err.Number & "): " & Err.Description, vbCritical, "Error"
    Resume Salida

End Sub

Sub ModeloDocEmpleados()
    Dim db As New CDataAccess
    Dim rs As ADODB.Recordset
    Dim fld As Object
    
    db.Initialize RedDataBase("BD_Empleados")
    db.TableName = "TB_DocumentosEmpleados"
    
    Set rs = db.SelectQuery("1", "0")
    With DocumentosEmpleados.Datos.ColumnHeaders
        .Clear
        For Each fld In rs.Fields
            .Add , fld.Name, fld.Name, 120
        Next fld
    End With
    
    rs.Close
    Set rs = Nothing
    db.CloseBD
End Sub

Function FormarRutaCarpetas(buscar As Variant, fldBuscar As Variant, fldTraer As String, Tb As String, Optional rtaBase As String)
    Dim rtDIR As String

    
    rtDIR = CDA_BuscarValores("BD_Empleados", _
                                                        Tb, _
                                                        buscar, _
                                                        fldBuscar, _
                                                        fldTraer)
    
    If Not rtDIR = "Nothing" Then FormarRutaCarpetas = rtaBase & rtDIR Else MsgBox "Sin resultados.", vbCritical, "Usuario"

End Function

Sub CargarSubCarpetas(IDCarpeta As String, numdoc As String)
    Dim db As New CDataAccess
    Dim SQL As String, dCarpetasql As String
    Dim rs As ADODB.Recordset
    Dim itm As ListItem
    Dim X As Long, cnmdoc As Long, cpdoc As Long
    
    db.Initialize RedDataBase("BD_Empleados")
    
    idCarpetasql = "'" & IDCarpeta & "'"
    numdoc = "'" & numdoc & "'"
    cnmdoc = (DocumentosEmpleados.Datos.ColumnHeaders("Nombre_Archivo").Index) - 1
    cpdoc = (DocumentosEmpleados.Datos.ColumnHeaders("Tipo_Archivo").Index) - 1
    
    SQL = "SELECT * FROM TB_CarpetasEmpleados  WHERE Numero_Documento = " & numdoc & " AND ID_Padre = " & idCarpetasql
    Set rs = db.ExecuteSQL(SQL)
    
    If rs.EOF Then
        DocumentosEmpleados.Datos.ListItems.Clear
        Exit Sub
    End If
    
    With DocumentosEmpleados.Datos.ListItems
        .Clear
        Do Until rs.EOF
            Set itm = .Add(Key:=rs.Fields("ID_Carpeta"), Text:=rs.Fields(0))
            For X = 1 To rs.Fields.Count - 1
                If X = cnmdoc Then
                    itm.ListSubItems.Add Text:=rs.Fields("Nombre_Carpeta"), ReportIcon:="CARPETA"
                ElseIf X = cpdoc Then
                    itm.ListSubItems.Add Text:="Carpeta"
                Else
                    itm.ListSubItems.Add Text:=""
                End If
            Next X
            rs.MoveNext
        Loop
    End With

rs.Close
Set rs = Nothing
db.CloseBD
End Sub

Sub CargarDocumentosCarpeta(IDCarpeta As String, numdoc As String)
    Dim db As New CDataAccess
    Dim SQL As String, IdCptaSql As String, ext As String, IcoArc As String
    Dim rs As ADODB.Recordset
    Dim itm As ListItem
    Dim X As Long
    
    db.Initialize RedDataBase("BD_Empleados")

    IdCptaSql = "'" & IDCarpeta & "'"
    numdoc = "'" & numdoc & "'"
    
    SQL = "SELECT * FROM TB_DocumentosEmpleados WHERE Numero_Documento = " & numdoc & " AND ID_Carpeta = " & IdCptaSql
    Set rs = db.ExecuteSQL(SQL)
    
    If rs.EOF Then
        GoTo Final
    End If
    
    With DocumentosEmpleados.Datos.ListItems
        
        Do Until rs.EOF
            ext = UCase(rs.Fields("Tipo_Archivo")) ' ---> UCase(Mid(rs.Fields("Nombre_Archivo"), InStrRev(rs.Fields("Nombre_Archivo"), ".") + 1))
            If IconoExiste(DocumentosEmpleados.ListaIconos, ext) Then IcoArc = ext Else IcoArc = "OTRO"

            Set itm = .Add(Text:=rs.Fields(0))
            For X = 1 To rs.Fields.Count - 1
                If rs.Fields(X).Name = "Nombre_Archivo" Then
                    itm.ListSubItems.Add Text:=rs.Fields(X), ReportIcon:=IcoArc
                Else
                    itm.ListSubItems.Add Text:=rs.Fields(X)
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

Sub AgregarDocumentosCarpetas(nDoc As String, Nombres As String, IDCarpeta As String, rBase As String, nmFolder As String)
    Dim db As New CDataAccess
    Dim campos As Variant, valores As Variant, FilePath As Variant
    Dim fd As FileDialog
    Dim RutaDestino As String, RootBaseDir As String, NombreArchivo As String, TipoArchivo As String, Mensaje As String
    Dim i As Long
    
    db.Initialize RedDataBase("BD_Empleados")
    db.TableName = "TB_DocumentosEmpleados"

' --- Ruta destino
    RootBaseDir = FormarRutaCarpetas(IDCarpeta, "ID_Carpeta", "Ruta_Base", "TB_CarpetasEmpleados")
    RutaDestino = rBase & RootBaseDir
    
' --- Verificar si la carpeta existe, sino crearla
    If Dir(RutaDestino, vbDirectory) = "" Then MkDir RutaDestino
    
    On Error Resume Next
    ' --- Crear cuadro de diálogo
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Selecciona uno o varios archivos"
        .AllowMultiSelect = True
        .Filters.Clear
        .Filters.Add "Todos los archivos admitidos", "*.pdf; *.xlsx; *.xls; *.xlsm; *.docx; *.doc; *.png; *.jpg; *.jpeg; *.bmp"
        .Filters.Add "Archivos PDF", "*.pdf"
        .Filters.Add "Archivos Excel", "*.xlsx; *.xls; *.xlsm"
        .Filters.Add "Archivos Word", "*.docx; *.doc"
        .Filters.Add "Imágenes", "*.png; *.jpg; *.jpeg; *.bmp"
        
        ' --- Mostrar diálogo
        If .Show = -1 Then
            Mensaje = "Archivos seleccionados:" & vbCrLf & String(50, "-") & vbCrLf
            
            For i = 1 To .SelectedItems.Count
                FilePath = .SelectedItems(i)
                NombreArchivo = Dir(FilePath)
                TipoArchivo = Mid(NombreArchivo, InStrRev(NombreArchivo, ".") + 1)

                ' Copiar archivo al destino
                FileCopy FilePath, RutaDestino & "\" & NombreArchivo
            
                ' --- Registrar en la Base de Datos
                campos = Array("Numero_Documento", "Nombres", "Fecha_Cargue", "Nombre_Archivo", "Tipo_Archivo", "ID_Carpeta", "Nombre_Carpeta", "Ruta_Archivo")
                valores = Array(nDoc, UCase(Nombres), Now, NombreArchivo, TipoArchivo, IDCarpeta, nmFolder, RootBaseDir & "\" & NombreArchivo)
                
                db.InsertRecord campos, valores
                
                ' Acumular en mensaje
                Mensaje = Mensaje & NombreArchivo & " | Tipo: " & UCase(TipoArchivo) & vbCrLf
            Next i

            ' --- Mostrar resumen
            MsgBox Mensaje, vbInformation, "Usuario"
        End If
    End With
    On Error GoTo 0
    
    db.CloseBD
End Sub

Sub AbrirDocumentoCarpetas(ruta As String)
' --- Verificar que exista la ruta
    If Dir(ruta) = "" Then
            MsgBox "El archivo no existe: " & ruta, vbCritical
            Exit Sub
    End If

' --- Abrir archivo
    Shell "explorer.exe """ & ruta & """", vbNormalFocus
End Sub

Sub EliminarDocumentosCarpetas(Documentos As ListView, RutaBase As String)
    Dim i As Long
    Dim Ncantidad As Long
    Dim ruta As String
    Dim Respuesta As VbMsgBoxResult
    Dim Item As ListItem
    Dim ID As String
    
    ' --- Validar que existan documentos  ---
    If Documentos.ListItems.Count < 1 Then Exit Sub
    Dim db As New CDataAccess
    
    Ncantidad = 0
    For i = 1 To Documentos.ListItems.Count
        ' Obtener ruta del archivo desde la columna "Ruta"
        If Documentos.ListItems(i).Checked = True Then
            Ncantidad = Ncantidad + 1
        End If
    Next i
    
    ' --- Confirmar eliminación ---
    Respuesta = MsgBox("¿Seguro deseas eliminar " & Ncantidad & " archivo(s)?", vbYesNo + vbQuestion, "Usuario")
    If Respuesta = vbNo Then Exit Sub
    
    db.Initialize RedDataBase("BD_Empleados")
    db.TableName = "TB_DocumentosEmpleados"
    
    ' --- Recorrer los elementos seleccionados ---
    For i = 1 To Documentos.ListItems.Count
        On Error Resume Next
        ' Obtener ruta del archivo desde la columna "Ruta"
        If Documentos.ListItems(i).Checked = True Then
            ID = Documentos.ListItems(i)
            ruta = RutaBase & Documentos.ListItems(i).ListSubItems((Documentos.ColumnHeaders("Ruta_Archivo").Index) - 1)
            
            db.DeleteRecord "ID", ID
            
            ' Verificar que exista antes de eliminar
            If Dir(ruta) <> "" Then
                Kill ruta
            Else
                MsgBox "No se encontró el archivo: " & ruta, vbExclamation, "Usuario"
            End If
        End If
        On Error GoTo 0
    Next i
    
    MsgBox "Se eliminaron correctamente los archivos seleccionados.", vbInformation, "Proceso completado"
    db.CloseBD
End Sub

' -----------------------------------------------------------------
' Función auxiliar NECESARIA para cargar las carpetas
' -----------------------------------------------------------------

Function NodeExists(tv As MSComctlLib.TreeView, ByVal Key As String) As Boolean
    On Error Resume Next
    Dim n As MSComctlLib.Node
    Set n = tv.Nodes(Key)
    NodeExists = (Err.Number = 0)
    Err.Clear
End Function

'--- Para crear una carpeta nueva a un empleado
Public Sub NewFolder(idFolder As String, nDoc As String, nmEmp As String, rbFldEmp As String, _
                                                    Optional ByVal openNameBox As Boolean = True, _
                                                    Optional nmF As Variant, _
                                                    Optional ByVal CreateFolder As Boolean = True, _
                                                    Optional ByVal AddTree As Boolean = True, _
                                                    Optional ByVal viewMsg As Boolean = True, _
                                                    Optional ByRef NewDIR As Variant, _
                                                    Optional ByVal Simulation As Boolean = False)

On Error GoTo ErrHandler

Dim db As New CDataAccess
Dim rs As ADODB.Recordset
Dim campos As Variant, valores As Variant

Dim nmFolder As String
Dim idNewFld As String
Dim nivelNuevo As Long
Dim rutaBasePadre As String
Dim rutaFinal As String
Dim SQL As String


' --- Inicializar

    db.Initialize RedDataBase("BD_Empleados")
    db.TableName = "TB_CarpetasEmpleados"
    
    
    If openNameBox Then
        nmFolder = Trim(InputBox("Escribe el nombre de la carpeta:", "Nueva carpeta"))
        If nmFolder = "" Then GoTo Salida
    Else
        nmFolder = nmF
    End If

' --- Obtener consecutivo de carpeta
    SQL = "SELECT COUNT(*) AS Total FROM TB_CarpetasEmpleados WHERE Numero_Documento = ?"

    Set rs = db.ExecuteSQL(Replace(SQL, "?", "'" & nDoc & "'"))

    idNewFld = "DIR_" & (rs.Fields("Total").Value + 1)
    NewDIR = idNewFld
    rs.Close

' --- Obtener nivel y ruta base del padre
    SQL = "SELECT Nivel, Ruta_Base FROM TB_CarpetasEmpleados WHERE Numero_Documento = ? AND ID_Carpeta = ?"
    Set rs = db.ExecuteSQL(Replace(Replace(SQL, "?", "'" & nDoc & "'", 1, 1), "?", "'" & idFolder & "'", 1, 1))

    If rs.EOF Then
        Err.Raise vbObjectError + 1001, , "No se encontró la carpeta padre."
    End If

    nivelNuevo = rs.Fields("Nivel").Value + 1
    rutaBasePadre = rs.Fields("Ruta_Base").Value
    rs.Close

' --- Crear carpeta física
    
    If CreateFolder Then
        rutaFinal = rbFldEmp & rutaBasePadre & "\" & nmFolder    '----> rbFldEmp & "\" & rutaBasePadre & "\" & nmFolder
        If Len(Dir(rutaFinal, vbDirectory)) > 0 Then
            MsgBox "La carpeta ya existe." & vbCrLf & rutaFinal, vbCritical, "Usuario"
            GoTo Salida
        End If
        
        If Not Simulation Then
            MkDir rutaFinal
            Auditotia_Empleados "flNUEVO", nDoc, "GESTION_DOCUMENTAL"
        Else
            MsgBox "Simulacion carpeta creada correctamente: " & vbCrLf & rutaFinal, vbInformation, "Usuario"
       End If
    End If

' --- Registrar en base de datos
    campos = Array("Numero_Documento", "Nombres", "ID_Carpeta", "Nombre_Carpeta", "ID_Padre", "Nivel", "Ruta_Base")
    valores = Array(nDoc, UCase(nmEmp), idNewFld, nmFolder, idFolder, nivelNuevo, rutaBasePadre & "\" & nmFolder)

    If Not Simulation Then db.InsertRecord campos, valores

    
' --- Agregar al TreeView
    If AddTree Then
        DocumentosEmpleados.Menu.Nodes.Add _
        idFolder, tvwChild, idNewFld, nmFolder
    End If
    
    If viewMsg Then MsgBox "Carpeta creada correctamente.", vbInformation, "Usuario"

Salida:
    If Not rs Is Nothing Then
        If rs.State = adStateOpen Then rs.Close
    End If
    Set rs = Nothing
    db.CloseBD
    Exit Sub

ErrHandler:
    MsgBox "Error (" & Err.Number & "): " & Err.Description, vbCritical, "Usuario"
    Resume Salida
End Sub
Public Sub ElimFolder(idFolder As String, nDoc As String, rtaBase As String, Optional ByVal vF As String = "ED20261.0")

On Error GoTo ErrHandler
Dim db As New CDataAccess
Dim rs As ADODB.Recordset
Dim nmFolder, rbfolder As String, SQL As String
Dim rtaelim As VbMsgBoxResult
Dim fso As Object
Dim fld As Object
Dim exF As Boolean
Dim cpsCda As Variant

' --- 1. Validar carpeta estructural (NO eliminable)

    exF = CDA_BuscarValores("BD_Empleados", _
                                                    "TB_EstructuraCarpetasEmpleados", _
                                                    Array(idFolder, vF), _
                                                    Array("ID_Carpeta", "Version"), _
                                                    "ID_Carpeta") = "Nothing"
                                                    
    If Not exF Then
        MsgBox "Err. La carpeta forma parte de la estructura principal.", vbCritical, "Usuario"
        GoTo ExitClean
    End If

' --- 2. Obtener nombre y ruta
    nmFolder = CDA_BuscarValores("BD_Empleados", _
                                                                "TB_CarpetasEmpleados", _
                                                                Array(nDoc, idFolder), _
                                                                Array("Numero_Documento", "ID_Carpeta"), _
                                                                "Nombre_Carpeta", _
                                                                Array("Ruta_Base"), _
                                                                cpsCda)

    If nmFolder = "Nothing" Then
        MsgBox "Err. No se encontró la carpeta.", vbCritical, "Usuario"
        GoTo ExitClean
    End If
    rbfolder = rtaBase & "\" & cpsCda(0)

    ' --- > Normalizar ruta
    If Right(rbfolder, 1) <> "\" Then rbfolder = rbfolder & "\"

' --- 3. Validar vacío lógico (BD)
    db.Initialize RedDataBase("BD_Empleados")
    SQL = "SELECT 1 FROM TB_CarpetasEmpleados WHERE Numero_Documento = ? AND ID_Padre = ?"
    Set rs = db.ExecuteSQL(Replace(Replace(SQL, "?", "'" & nDoc & "'", 1, 1), "?", "'" & idFolder & "'", 1, 1))

    If Not rs.EOF Then
        MsgBox "Err. La carpeta debe estar completamente vacia.", vbCritical, "Usuario"
        GoTo ExitClean
    End If
    rs.Close

    SQL = "SELECT 1 FROM TB_DocumentosEmpleados WHERE Numero_Documento = ? AND ID_Carpeta = ?"
    Set rs = db.ExecuteSQL(Replace(Replace(SQL, "?", "'" & nDoc & "'", 1, 1), "?", "'" & idFolder & "'", 1, 1))

    If Not rs.EOF Then
        MsgBox "Err. La carpeta debe estar completamente vacia.", vbCritical, "Usuario"
        GoTo ExitClean
    End If
    rs.Close

' --- 4. Confirmación del usuario
    rtaelim = MsgBox("¿Desea eliminar la carpeta """ & nmFolder & """?" & vbCrLf & _
        "Este proceso es irreversible.", vbYesNo + vbQuestion, "Usuario")

    If rtaelim = vbNo Then GoTo ExitClean

' --- 5. Validación y eliminación FÍSICA
    Set fso = CreateObject("Scripting.FileSystemObject")

    If Not fso.FolderExists(rbfolder) Then
        MsgBox "Err. La carpeta no existe físicamente.", vbCritical, "Usuario"
        GoTo ExitClean
    End If
    
    Set fld = fso.GetFolder(rbfolder)
    
' --- 5.1 Eliminar archivos ocultos / sistema
    Call EliminarArchivosOcultos(rbfolder)
    
    ' --- > Volver a obtener la carpeta (refresco)
    Set fld = fso.GetFolder(rbfolder)
    
    ' ---> Validación final de seguridad
    If fld.Files.Count > 0 Or fld.SubFolders.Count > 0 Then
        MsgBox "Err. La carpeta contiene archivos visibles o subcarpetas.", _
               vbCritical, "Usuario"
        GoTo ExitClean
    End If
    
' --- 5.2 Eliminar carpeta
    fld.Delete True

' --- 6. Eliminación en BD
    
    db.TableName = "TB_CarpetasEmpleados"
    db.DeleteWhere _
        Array("Numero_Documento", "ID_Carpeta"), _
        Array(nDoc, idFolder)

' --- 7. Eliminación en el Menu TreeView
    DocumentosEmpleados.Menu.Nodes.Remove idFolder

    MsgBox "La carpeta """ & nmFolder & """ fue eliminada correctamente.", vbInformation, "Usuario"

ExitClean:
    If Not rs Is Nothing Then If rs.State = adStateOpen Then rs.Close
    Set rs = Nothing
    db.CloseBD
    Exit Sub

ErrHandler:
    MsgBox "Error al eliminar carpeta:" & vbCrLf & Err.Description, vbCritical, "Sistema"
    Resume ExitClean

End Sub
'--  FUNCION AUXILIAR
Public Sub EliminarArchivosOcultos(ByVal RutaCarpeta As String)

    Dim fso As Object
    Dim fld As Object
    Dim f As Object

    Set fso = CreateObject("Scripting.FileSystemObject")

    If Not fso.FolderExists(RutaCarpeta) Then Exit Sub

    Set fld = fso.GetFolder(RutaCarpeta)

    For Each f In fld.Files
        If (f.Attributes And vbHidden) <> 0 _
        Or (f.Attributes And vbSystem) <> 0 Then
            On Error Resume Next
            f.Delete True
            On Error GoTo 0
        End If
    Next f

End Sub

' ---> Procedimiento para crear la estructura documental de un empleado
Public Sub EmpleadoAddFolders(ByVal nDoc As String, ByVal nmEmp As String, fVersion As String, Optional ByVal confirmar As Boolean = True)

    On Error GoTo ErrHandler

    Dim db As New CDataAccess
    Dim rs As ADODB.Recordset
    Dim campos As Variant, valores As Variant
    Dim rtaDocEmp As String, rtaFisica As String, rtaBase As String, rtaBaseEmp As String
    Dim SQL As String
    
    ' ---> 1. Inicializar conexión
    db.Initialize RedDataBase("BD_Empleados")

    ' ---> 2. Obtener estructura base de carpetas
    db.TableName = "TB_FormatVersions"
    Set rs = db.SelectQuery("Version", fVersion)

    If Not rs.Fields("Activo") Then GoTo ExitClean
    rs.Close
    
    db.TableName = "TB_EstructuraCarpetasEmpleados"
    Set rs = db.SelectQuery("Version", fVersion)
     
    If rs.EOF Then
        Err.Raise vbObjectError + 2001, , _
        "La estructura base de carpetas no está definida."
    End If

    ' ---> 3. Definir ruta base documental (AJUSTAR)
    rtaDocEmp = RedDataBase("Doc_Empleados")
    rtaFisica = rtaDocEmp & "\" & nDoc
    rtaBase = CDA_BuscarValores("BD_RutasAcceso", "TB_RutasBaseDatos", "Doc_Empleados", "Base_Datos", "Ruta_Conexion")
    rtaBaseEmp = rtaBase & "\" & nDoc
    
    ' --->  4. Crear carpeta raíz del empleado
    If Dir(rtaFisica, vbDirectory) = "" Then
        MkDir rtaFisica
    End If

    ' --->  5. Insertar estructura y crear carpetas físicas
    db.TableName = "TB_CarpetasEmpleados"

    Do Until rs.EOF

        campos = Array( _
            "Numero_Documento", _
            "Nombres", _
            "ID_Carpeta", _
            "Nombre_Carpeta", _
            "ID_Padre", _
            "Nivel", _
            "Ruta_Base" _
        )

        valores = Array( _
            nDoc, _
            UCase(nmEmp), _
            rs.Fields("ID_Carpeta"), _
            rs.Fields("Nombre_Carpeta"), _
            rs.Fields("ID_Padre"), _
            rs.Fields("Nivel"), _
            rs.Fields("Ruta_Base") _
        )

        '--- Registro en base de datos
        db.InsertRecord campos, valores

        '--- Crear carpeta física
        Dim rutaFinal As String
        rutaFinal = rtaFisica & rs.Fields("Ruta_Base")

        If Dir(rutaFinal, vbDirectory) = "" Then
            MkDir rutaFinal
        End If

        rs.MoveNext
    Loop

    rs.Close
    Set rs = Nothing

    ' ---> 6. Registrar sistema documental del empleado
    db.TableName = "TB_SistemaEmpleados"

    campos = Array( _
        "Numero_Documento", _
        "Nombres", _
        "RutaBase_Documentacion", _
        "Activo", _
        "Fecha_Creacion", _
        "Fecha_Modifica" _
    )

    valores = Array( _
        nDoc, _
        UCase(nmEmp), _
        rtaBaseEmp, _
        True, _
        Now, _
        Now _
    )

    db.InsertRecord campos, valores
    Auditotia_Empleados "ESTRUCTURA", nDoc, "GESTION_DOCUMENTAL"

    If confirmar Then MsgBox "Estructura documental creada correctamente.", _
           vbInformation, "HaeppyCore"

ExitClean:
    On Error Resume Next
    db.CloseBD
    Exit Sub

'--------------------------------------------------
' Manejo de errores centralizado
'--------------------------------------------------
ErrHandler:
    MsgBox "Error al crear la estructura documental:" & vbCrLf & _
           Err.Description, vbCritical, "HaeppyCore"
    Resume ExitClean
End Sub

'------------------------------------------------------
' --- Procedimientos de la Ficha de Empleados
'------------------------------------------------------
Public Sub updateEmpleado(ByRef nDoc As String, _
                       ByRef cpos As Variant, _
                       ByRef mpg As MSForms.MultiPage, _
                       Optional ByRef paramCpos As Variant)

    On Error GoTo ErrHandler
    
    Dim db As New CDataAccess
    Dim rs As ADODB.Recordset
    Dim ctrl As Control
    Dim dbCamp As Collection
    Dim dbVal As Collection
    Dim Svrec As Boolean
    Dim i As Long
    Dim ContCp As Variant
    Dim pmField As String, pmValue As Variant
    Dim nmTB As String
    
    ' Inicializar colecciones
    Set dbCamp = New Collection
    Set dbVal = New Collection
    
    db.Initialize RedDataBase("BD_Empleados")
    db.TableName = "TB_TempReg"
    
    Debug.Print cpos(0)(0) & " | " & cpos(0)(1)
    
    GoTo CleanExit
    
'    ' Verificar si ya existe el registro
'    Set rs = db.SelectQuery("Numero_Documento", nDoc)
'    If rs.EOF Then Svrec = True Else Svrec = False
'    rs.Close
'    Set rs = Nothing
    
    ' Recorrer páginas configuradas
    For i = LBound(cpos) To UBound(cpos)
        
        ContCp = cpos(i)(0)
        nmTB = cpos(i)(1)
        
        ' Verificar si ya existe el registro
        Set rs = db.SelectQuery("Numero_Documento", nDoc)
        If rs.EOF Then Svrec = True Else Svrec = False
        rs.Close
        Set rs = Nothing
        
        For Each ctrl In mpg.Pages(ContCp).controls
            
            Select Case TypeName(ctrl)
                Case "TextBox", "ComboBox"
                    
                    If ctrl.Tag <> "NO_DB" Then
                        dbCamp.Add ctrl.Name
                        dbVal.Add NormalizarValorBD(Trim(ctrl.Value))
                    End If
                    
            End Select
        Next ctrl
    Next i
    
    ' --- Agregar campos de parametros
    For i = LBound(paramCpos) To UBound(paramCpos)
        pmField = paramCpos(i)(0)
        pmValue = paramCpos(i)(1)
        
        dbCamp.Add pmField
        If VarType(pmValue) = vbString Then
            dbVal.Add NormalizarValorBD(Trim(pmValue))
        Else
            dbVal.Add pmValue
        End If
    Next i
       
    
    ' Insertar o actualizar una sola vez
    Dim arrFields As Variant
    Dim arrValues As Variant

    
    arrFields = CollectionToArray(dbCamp)
    arrValues = CollectionToArray(dbVal)
    
    If Svrec Then
        db.InsertRecord arrFields, arrValues
        Auditotia_Empleados "NUEVO", nDoc, "REGTEMP"
    Else
        db.UpdateRecord arrFields, arrValues, "Numero_Documento", nDoc
        Auditotia_Empleados "MODIFICAR", nDoc, "REGTEMP"
    End If

    MsgBox "Registro termporal, guardado correctamente.", vbInformation, "Usuario"

CleanExit:
    Set dbCamp = Nothing
    Set dbVal = Nothing
    db.CloseBD
    Exit Sub

ErrHandler:
    MsgBox "Error en SaveTempReg: " & Err.Description, vbCritical
    Resume CleanExit

End Sub


'------------------------------------------------------
' --- Procedimientos del Registro de Empleados
'------------------------------------------------------
Public Sub ProgressSteps(ByVal Step As Integer, ByRef imgStatus As MSForms.Image)

    Dim rutas(0 To 5) As String
    Dim basePath As String
    
    Call RedAcCnn
    basePath = RedAcceso & "\Iconos\Interfaz\9. RegistroEmpleado\enc\"

    rutas(0) = basePath & "encStatusProgressEmpty.jpg"
    rutas(1) = basePath & "encStatusProgressStep1.jpg"
    rutas(2) = basePath & "encStatusProgressStep2.jpg"
    rutas(3) = basePath & "encStatusProgressStep3.jpg"
    rutas(4) = basePath & "encStatusProgressStep4.jpg"
    rutas(5) = basePath & "encStatusProgressStep5.jpg"

    ' --- Validar paso
    If Step < 0 Or Step > 5 Then
        MsgBox "Paso de progreso inválido.", vbExclamation, "HaeppyCore"
        Exit Sub
    End If

    ' --- Asignar imagen
    With imgStatus
        .Picture = LoadPicture(rutas(Step))
        .PictureSizeMode = fmPictureSizeModeStretch
    End With

End Sub

Public Sub SaveTempReg(ByRef nDoc As String, _
                       ByRef cpos As Variant, _
                       ByRef mpg As MSForms.MultiPage, _
                       Optional ByRef paramCpos As Variant)

    On Error GoTo ErrHandler
    
    Dim db As New CDataAccess
    Dim rs As ADODB.Recordset
    Dim ctrl As Control
    Dim dbCamp As Collection
    Dim dbVal As Collection
    Dim Svrec As Boolean
    Dim i As Long
    Dim ContCp As Variant
    Dim pmField As String, pmValue As Variant
    
    ' Inicializar colecciones
    Set dbCamp = New Collection
    Set dbVal = New Collection
    
    db.Initialize RedDataBase("BD_Empleados")
    db.TableName = "TB_TempReg"
    
    ' Verificar si ya existe el registro
    Set rs = db.SelectQuery("Numero_Documento", nDoc)
    
    If rs.EOF Then Svrec = True Else Svrec = False
    
    rs.Close
    Set rs = Nothing
    
    ' Recorrer páginas configuradas
    For i = LBound(cpos) To UBound(cpos)
        
        ContCp = cpos(i)
        
        For Each ctrl In mpg.Pages(ContCp).controls
            
            Select Case TypeName(ctrl)
                Case "TextBox", "ComboBox"
                    
                    If ctrl.Tag <> "NO_DB" Then
                        dbCamp.Add ctrl.Name
                        dbVal.Add NormalizarValorBD(Trim(ctrl.Value))
                    End If
                    
            End Select
        Next ctrl
    Next i
    
    ' --- Agregar campos de parametros
    For i = LBound(paramCpos) To UBound(paramCpos)
        pmField = paramCpos(i)(0)
        pmValue = paramCpos(i)(1)
        
        dbCamp.Add pmField
        If VarType(pmValue) = vbString Then
            dbVal.Add NormalizarValorBD(Trim(pmValue))
        Else
            dbVal.Add pmValue
        End If
    Next i
       
    
    ' Insertar o actualizar una sola vez
    Dim arrFields As Variant
    Dim arrValues As Variant

    
    arrFields = CollectionToArray(dbCamp)
    arrValues = CollectionToArray(dbVal)
    
    If Svrec Then
        db.InsertRecord arrFields, arrValues
        Auditotia_Empleados "NUEVO", nDoc, "REGTEMP"
    Else
        db.UpdateRecord arrFields, arrValues, "Numero_Documento", nDoc
        Auditotia_Empleados "MODIFICAR", nDoc, "REGTEMP"
    End If

    MsgBox "Registro termporal, guardado correctamente.", vbInformation, "Usuario"

CleanExit:
    Set dbCamp = Nothing
    Set dbVal = Nothing
    db.CloseBD
    Exit Sub

ErrHandler:
    MsgBox "Error en SaveTempReg: " & Err.Description, vbCritical
    Resume CleanExit

End Sub


Sub LoadTemReg(ByRef nDoc As String)

    Dim db As New CDataAccess
    Dim rs As ADODB.Recordset
    Dim pgs As Variant
    Dim i As Long
    Dim pageName As String
    Dim statusField As String
    
    db.Initialize RedDataBase("BD_Empleados")
    db.TableName = "TB_TempReg"
    
    Set rs = db.SelectQuery("Numero_Documento", nDoc)
    
    If rs.EOF Then GoTo ExitClean
    
    '==============================
    ' CARGA DE PÁGINAS DINÁMICA
    '==============================
    
    pgs = Array( _
        Array("Basicos", "Status_Basicos"), _
        Array("Contacto", "Status_Contacto"), _
        Array("Contrato", "Status_Contrato"), _
        Array("Afiliacion", ""), _
        Array("Pago", "Status_Pago"), _
        Array("Notas", "") _
    )
    
    For i = LBound(pgs) To UBound(pgs)
        
        pageName = pgs(i)(0)
        statusField = pgs(i)(1)
        
        ' Cargar datos
        Call CargarDatosEnContenedor(rs, _
             Registro_Empleados.Paginas.Pages(pageName), False)
        
        ' Manejar estado si aplica
        If statusField <> "" Then
            
            If rs.Fields(statusField).Value = True Then
                
                Registro_Empleados.controls(statusField).Caption = 0
                
                Call BloquearControles( _
                    Registro_Empleados.Paginas.Pages(pageName), True)
                    
            Else
                Registro_Empleados.controls(statusField).Caption = 1
            End If
            
        End If
        
        ' Validar Step
        Call validStep(Registro_Empleados.Paginas.Pages(pageName))
        
    Next i
    
    '==============================
    ' CAMPOS ESPECIALES
    '==============================
    
    Registro_Empleados.Numero_Documento = rs.Fields("Numero_Documento")
    Registro_Empleados.Nombres = _
        Application.WorksheetFunction.Proper(rs.Fields("Nombres"))
        
    Registro_Empleados.CargoRapido = _
        Application.WorksheetFunction.Proper(Nz(rs.Fields("Cargo")))
    
    '==============================
    ' PROGRESO
    '==============================
    
    Call ProgressSteps(rs.Fields("Complete_Steps"), _
                       Registro_Empleados.encStatusProgress)
                       
    Registro_Empleados.Step.Caption = rs.Fields("Complete_Steps")
    
    Registro_Empleados.Numero_Documento.Tag = "LOC"

ExitClean:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    db.CloseBD
    
End Sub

Public Sub ConsolidarEmpleado(ByVal nDoc As String, Optional ByVal confirmarmsg As Boolean = True)

    Dim db As New CDataAccess
    Dim rsTemp As ADODB.Recordset
    
    On Error GoTo ErrHandler
    
    db.Initialize RedDataBase("BD_Empleados")
    
    '------------------------------------
    ' Obtener registro temporal
    '------------------------------------
    db.TableName = "TB_TempReg"
    Set rsTemp = db.SelectQuery("Numero_Documento", nDoc)
    
    If rsTemp.EOF Then
        MsgBox "No existe registro temporal para consolidar.", vbExclamation
        GoTo CleanExit
    End If
    
    '------------------------------------
    ' Iniciar transacción
    '------------------------------------
    db.BeginTrans
    
    '------------------------------------
    ' Insertar en tablas reales
    '------------------------------------
    InsertarDesdeTemp db, rsTemp, "TB_BasicosEmpleados"
    InsertarDesdeTemp db, rsTemp, "TB_AfiliacionEmpleados"
    InsertarDesdeTemp db, rsTemp, "TB_ContactoEmpleados"
    InsertarDesdeTemp db, rsTemp, "TB_ContratosEmpleados"
    InsertarDesdeTemp db, rsTemp, "TB_PagoEmpleados"
    
    '------------------------------------
    ' Eliminar registro temporal
    '------------------------------------
    db.TableName = "TB_TempReg"
    db.DeleteRecord "Numero_Documento", nDoc
    
    db.CommitTrans
    Auditotia_Empleados "NUEVO", nDoc
    If confirmarmsg Then MsgBox "Empleado consolidado correctamente.", vbInformation, "Usuario"

CleanExit:
    On Error Resume Next
    If Not rsTemp Is Nothing Then rsTemp.Close
    db.CloseBD
    Exit Sub

ErrHandler:
    db.RollbackTrans
    MsgBox "Error al consolidar empleado: " & Err.Description, vbCritical
    Resume CleanExit

End Sub

Private Sub InsertarDesdeTemp(ByRef db As CDataAccess, _
                               ByRef rsTemp As ADODB.Recordset, _
                               ByVal nombreTabla As String)

    Dim rsSchema As ADODB.Recordset
    Dim campo As ADODB.field
    
    Dim arrFields() As String
    Dim arrValues() As Variant
    Dim i As Long
    
    '------------------------------------
    ' Obtener estructura real
    '------------------------------------
    Set rsSchema = db.GetTableSchema(nombreTabla)
    
    ReDim arrFields(0 To rsSchema.Fields.Count - 1)
    ReDim arrValues(0 To rsSchema.Fields.Count - 1)
    
    i = 0
    
    For Each campo In rsSchema.Fields
        
        ' Omitir campos Identity
        If (campo.Attributes And adFldAutoIncrement) = 0 Then
            
            ' Validar que exista en TempReg
            On Error Resume Next
            arrValues(i) = rsTemp.Fields(campo.Name).Value
            
            If Err.Number = 0 Then
                arrFields(i) = campo.Name
                i = i + 1
            End If
            
            Err.Clear
            On Error GoTo 0
            
        End If
        
    Next campo
    
    If i > 0 Then
        
        ReDim Preserve arrFields(0 To i - 1)
        ReDim Preserve arrValues(0 To i - 1)
        
        db.TableName = nombreTabla
        db.InsertRecord arrFields, arrValues
        
    End If
    
    rsSchema.Close

End Sub

'-----------------------------------------------------
' --- Procedimientos de la Ficha de Selección
'-----------------------------------------------------
Public Sub RegisterFichaSeleccion(ByRef vF As String, _
                                                                                ByRef nDoc As String, _
                                                                                ByRef nmEmp As String, _
                                                                                ByRef Cargo As String, _
                                                                                ByRef Centro_Trabajo As String, _
                                                                                ByRef Area_Trabajo As String, _
                                                                                Optional ByRef Fecha_Ingreso As Variant, _
                                                                                Optional ByRef idF As Variant)

Dim db As New CDataAccess
Dim rs As ADODB.Recordset
Dim cps As Variant, vls As Variant
Dim SQL As String
Dim Continuar As Boolean
Dim rta As Variant

db.Initialize RedDataBase("BD_Empleados")
db.TableName = "TB_FichasSeleccion"

rta = CDA_BuscarValores("BD_Empleados", "TB_FormatVersions", vF, "Version", "Activo")
If rta <> "Nothing" Then Continuar = rta Else GoTo CleanExit

If Not Continuar Then
    MsgBox "Err. Version de estructura no se encuentra activa.", vbCritical, "Usuario"
    GoTo CleanExit
End If

SQL = "SELECT COUNT(*) AS Total FROM TB_FichasSeleccion WHERE Numero_Documento = ?"
Set rs = db.ExecuteSQL(Replace(SQL, "?", "'" & nDoc & "'"))

If rs.EOF Then
    idF = 1
Else
    idF = rs.Fields("Total").Value + 1
End If

If IsNull(Fecha_Ingreso) Then Fecha_Ingreso = Now

cps = Array("Version", "IdFicha", "Numero_Documento", "Nombres", "Cargo", "Centro_Trabajo", "Area_Trabajo", "Fecha_Ingreso", _
                        "Fecha_Inicio", "Estado")
vls = Array(vF, idF, nDoc, nmEmp, Cargo, Centro_Trabajo, Area_Trabajo, Fecha_Ingreso, Now, "En proceso")

db.InsertRecord cps, vls

CleanExit:
    
    On Error Resume Next
    
    If Not rs Is Nothing Then rs.Close
    db.CloseBD
    
    Exit Sub
End Sub


Public Sub CrearDetalleFichaSeleccion(ByRef nDoc As String, ByRef nmEmp As String, ByRef vF As String, ByRef idF As Long)

    Dim db As New CDataAccess
    Dim rsOrigen As ADODB.Recordset
    Dim rsDestinoSchema As ADODB.Recordset
    
    Dim campo As ADODB.field
    
    Dim arrFields() As String
    Dim arrValues() As Variant
    Dim i As Long
    Dim Continuar As Boolean
    Dim rta As Variant
    Dim cps As Variant, vls As Variant
    
    
    
    On Error GoTo ErrHandler
    rta = CDA_BuscarValores("BD_Empleados", "TB_FormatVersions", vF, "Version", "Activo")
    If rta <> "Nothing" Then Continuar = rta Else GoTo CleanExit

    If Not Continuar Then GoTo CleanExit
    
    db.Initialize RedDataBase("BD_Empleados")

    
    ' ---- Procedimiento para trasladar la estrucutra de ficha de selección
    
    db.TableName = "TB_EstructuraFichaSeleccion"
    Set rsOrigen = db.SelectQuery("Version", vF)
    
    cps = Array("IdFicha", _
                                "Numero_Documento", _
                                "Nombres", _
                                "Documento", _
                                "ID_Documento", _
                                "Grupo_Documento", _
                                "Equivalencia_DIR", _
                                "Color_Documento")
                                
    db.TableName = "TB_DetalleFichaSeleccion"
    Do Until rsOrigen.EOF
        
        vls = Array(idF, _
                                nDoc, _
                                nmEmp, _
                                rsOrigen.Fields("Documento"), _
                                rsOrigen.Fields("ID_Documento"), _
                                rsOrigen.Fields("Grupo_Documento"), _
                                rsOrigen.Fields("Equivalencia_DIR"), _
                                rsOrigen.Fields("Color_Documento") _
                                )
        db.InsertRecord cps, vls
        rsOrigen.MoveNext
    Loop
    
CleanExit:
    
    On Error Resume Next
    
    If Not rsOrigen Is Nothing Then rsOrigen.Close
    
    db.CloseBD
    
    Exit Sub

    
ErrHandler:

    MsgBox "Error generando detalle de ficha de selección: " & Err.Description, vbCritical
    
    Resume CleanExit

End Sub

