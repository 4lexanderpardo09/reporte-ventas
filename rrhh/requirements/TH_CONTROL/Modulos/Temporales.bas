Attribute VB_Name = "Temporales"
Option Explicit

' ==============================
' Diccionarios globales
' ==============================

Private DicEmpFolders As Object                ' NombreCarpeta -> Cedula
Private DicRutaBaseEmpleado As Object          ' Cedula -> RutaBase_Documentacion
Private DicEquivalencias As Object             ' CarpetaVieja -> ID_Carpeta
Private DicCarpetasEmpleado As Object          ' Cedula|ID_Carpeta -> Ruta_Base
Private nDoc As String
Private nmEmp As String
Private tpDoc As String
Private nmDoc As String
Private rtBDoc As String
Private cDIr As String
Private nmDIR As String

' ==============================
' Configuración
' ==============================

Public Const MODO_SIMULACION As Boolean = False

Sub Temp_Estructuras()
    Dim db As New CDataAccess
    Dim rs As ADODB.Recordset
    Dim SQL As String
    db.Initialize RedDataBase("BD_Empleados")
    SQL = "SELECT Numero_Documento, Nombres FROM TB_BasicosEmpleados"
    Set rs = db.ExecuteSQL(SQL)
    
    Do Until rs.EOF
        If rs.Fields("Numero_Documento") Then _
        EmpleadoAddFolders rs.Fields("Numero_Documento"), rs.Fields("Nombres"), "ED20261.0", False
        rs.MoveNext
    Loop
    
    MsgBox "Proceso completo", vbInformation, "Usuario"
    
    
End Sub

Public Sub tempFolderList()

    On Error GoTo ErrHandler
    
    Dim fDialog As FileDialog
    Dim rootPath As String
    Dim ws As Worksheet
    Dim nextRow As Long
    
    '=============================
    ' Seleccionar carpeta raíz
    '=============================
    
    Set fDialog = Application.FileDialog(msoFileDialogFolderPicker)
    
    With fDialog
        .Title = "Seleccione la carpeta raíz a analizar"
        If .Show <> -1 Then Exit Sub
        rootPath = .SelectedItems(1)
    End With
    
    '=============================
    ' Crear nuevo libro Excel
    '=============================
    
    Workbooks.Add
    Set ws = ActiveWorkbook.ActiveSheet
    
    ws.Name = "FolderList"
    
    ' Encabezados
    ws.Range("A1").Value = "Ruta_Completa"
    ws.Range("B1").Value = "Nombre"
    ws.Range("C1").Value = "Nivel"
    ws.Range("D1").Value = "Carpeta_Padre"
    ws.Range("E1").Value = "Tipo"
    
    nextRow = 2
    
    '=============================
    ' Iniciar escaneo
    '=============================
    
    ScanFoldersExcel rootPath, 0, "", ws, nextRow
    
    ' Ajustar columnas
    ws.Columns("A:E").AutoFit
    
    MsgBox "Proceso terminado correctamente.", vbInformation
    Exit Sub

ErrHandler:
    MsgBox "Error: " & Err.Description, vbCritical

End Sub
Private Sub ScanFoldersExcel(ByVal folderPath As String, _
                             ByVal nivel As Long, _
                             ByVal parentPath As String, _
                             ByRef ws As Worksheet, _
                             ByRef nextRow As Long)

    Dim fso As Object
    Dim folder As Object
    Dim subFolder As Object
    Dim file As Object
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(folderPath)
    
    '=============================
    ' Registrar carpeta actual
    '=============================
    
    ws.Cells(nextRow, 1).Value = folder.Path
    ws.Cells(nextRow, 2).Value = folder.Name
    ws.Cells(nextRow, 3).Value = nivel
    ws.Cells(nextRow, 4).Value = parentPath
    ws.Cells(nextRow, 5).Value = "Carpeta"
    
    nextRow = nextRow + 1
    
    '=============================
    ' Registrar archivos
    '=============================
    
    For Each file In folder.Files
        ws.Cells(nextRow, 1).Value = file.Path
        ws.Cells(nextRow, 2).Value = file.Name
        ws.Cells(nextRow, 3).Value = nivel + 1
        ws.Cells(nextRow, 4).Value = folder.Path
        ws.Cells(nextRow, 5).Value = "Archivo"
        
        nextRow = nextRow + 1
    Next
    
    '=============================
    ' Recorrer subcarpetas
    '=============================
    
    For Each subFolder In folder.SubFolders
        ScanFoldersExcel subFolder.Path, nivel + 1, folder.Path, ws, nextRow
    Next

End Sub

' ----------------------------------------------------------------------------------------------------------------------------------
' ----------------------------------------------------------------------------------------------------------------------------------
' ----------------------------------------------------------------------------------------------------------------------------------
' ----------------------------------------------------------------------------------------------------------------------------------
Public Sub tempMigracionDocumental()

    Dim rutaRaiz As String
    Dim fso As Object
    Dim carpeta As Object
    Dim subCarpeta As Object
    Dim db As New CDataAccess
    Dim rs As ADODB.Recordset
    Dim rs2 As ADODB.Recordset
    Dim impb As Boolean, Continuar As Boolean
    
    
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    rutaRaiz = SeleccionarCarpeta()
    If rutaRaiz = "" Then Exit Sub
    
    db.Initialize RedDataBase("BD_Empleados")
    db.TableName = "TempEmpFolders"
    
    ' 2?? Escanear estructura completa
    Set carpeta = fso.GetFolder(rutaRaiz)
    Continuar = True
    For Each subCarpeta In carpeta.SubFolders
        db.TableName = "TempEmpFolders"
        Set rs = db.SelectQuery("Nombres", subCarpeta.Name)
            
             If Not rs.EOF Then
                impb = rs.Fields("Importardo")
                    
                If Not impb Then
                    Dim Cedula As String
                    Dim RutaBaseDoc As String
                    
                    Cedula = rs.Fields("Cedula")
                    
                    
                    If CDA_BuscarValores("BD_Empleados", "TB_BasicosEmpleados", Cedula, "Numero_Documento", "Numero_Documento") = "Nothing" Then _
                    Continuar = False
                    
                    If Continuar Then
                        db.UpdateRecord Array("Importardo"), Array(True), "Cedula", Cedula
                        
                        db.TableName = "TB_SistemaEmpleados"
                        Set rs2 = db.SelectQuery("Numero_Documento", Cedula)
                        
                        RutaBaseDoc = rs2.Fields("RutaBase_Documentacion")
                        nDoc = rs2.Fields("Numero_Documento")
                        nmEmp = rs2.Fields("Nombres")
                                            
        '                EscanearCarpetaRaiz subCarpeta.Path, subCarpeta.Name
                        ProcesarEmpleado Cedula, RutaBaseDoc, subCarpeta.Path
                        rs2.Close
                    End If
                End If
            
            Else
            
                Dim cps As Variant
                Dim vls As Variant
                
                cps = Array("Nombres")
                vls = Array(subCarpeta.Name)
                db.TableName = "TempEmpSinReg"
                
                db.InsertRecord cps, vls
            
            End If
        rs.Close
    Next subCarpeta
    
    MsgBox "Proceso finalizado correctamente.", vbInformation

End Sub

Private Function SeleccionarCarpeta() As String

    Dim fd As FileDialog
    
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    
    fd.Title = "Seleccione la carpeta raíz de documentos antiguos"
    
    If fd.Show = -1 Then
        SeleccionarCarpeta = fd.SelectedItems(1)
    Else
        SeleccionarCarpeta = ""
    End If

End Function

Private Sub EscanearCarpetaRaiz(ByVal rutaRaiz As String, ByVal nmFolder As String)

    Dim fso As Object
    Dim carpeta As Object
    Dim subCarpeta As Object
    Dim db As New CDataAccess
    Dim rs As ADODB.Recordset
    Dim rs2 As ADODB.Recordset
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set carpeta = fso.GetFolder(rutaRaiz)
    
    db.Initialize RedDataBase("BD_Empleados")
    db.TableName = "TempEmpFolders"
    
    For Each subCarpeta In carpeta.SubFolders
        Set rs = db.SelectQuery("Nombres", subCarpeta.Name)

        If Not rs.EOF Then
            
            Dim Cedula As String
            Dim RutaBaseDoc As String
            
            Cedula = rs.Fields("Cedula")

            db.TableName = "TB_SistemaEmpleados"
            Set rs2 = db.SelectQuery("Numero_Documento", Cedula)
            
            RutaBaseDoc = rs2.Fields("RutaBase_Documentacion")
            nDoc = rs2.Fields("Numero_Documento")
            nmEmp = rs2.Fields("Nombres")
                                    
            ProcesarEmpleado Cedula, RutaBaseDoc, subCarpeta.Path
            rs2.Close
        End If
        
        EscanearCarpetaRaiz subCarpeta.Path, subCarpeta.Name
        
            rs.Close
            
    Next subCarpeta

End Sub
Private Sub ProcesarEmpleado(ByVal Cedula As String, _
                             ByVal RutaBaseDoc As String, _
                             ByVal RutaEncontrada As String)

    Dim fso As Object
    Dim carpeta As Object
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set carpeta = fso.GetFolder(RutaEncontrada)
    
    RecorrerRamaEmpleado Cedula, RutaBaseDoc, carpeta

End Sub
Private Sub RecorrerRamaEmpleado(ByVal Cedula As String, _
                                 ByVal RutaBaseDoc As String, _
                                 ByVal carpeta As Object)

    Dim subCarpeta As Object
    Dim archivo As Object
    Dim idCarpetaDestino As String
    Dim rutaDestinoFinal As String
    Dim clave As String
    Dim db As New CDataAccess
    Dim rs As ADODB.Recordset, rs2 As ADODB.Recordset
    Dim SQL As String
    
    ' Buscar equivalencia
    db.Initialize RedDataBase("BD_Empleados")
    db.TableName = "TempEquivalencias"
    
    Set rs = db.SelectQuery("Carpeta", carpeta.Name)
    If Not rs.EOF Then
        idCarpetaDestino = rs.Fields("Equivalencia")
    Else
        idCarpetaDestino = "DIR_32"
    End If
    
    clave = idCarpetaDestino

    SQL = "SELECT * FROM TB_EstructuraCarpetasEmpleados WHERE Version = 'ED20261.0' AND ID_Carpeta = '" & clave & "'"
    
    db.TableName = "TB_EstructuraCarpetasEmpleados"
    
    
    
    Set rs2 = db.ExecuteSQL(SQL)
    
    cDIr = clave
    nmDIR = rs2.Fields("Nombre_Carpeta")
    
    Call RedAcCnn
    rutaDestinoFinal = RedAcceso & RutaBaseDoc & rs2.Fields("Ruta_Base")
    
'    CrearCarpetaSiNoExiste rutaDestinoFinal
    
    ' Copiar archivos
    For Each archivo In carpeta.Files
        nmDoc = archivo.Name
        rtBDoc = rs2.Fields("Ruta_Base") & "\" & nmDoc
        tpDoc = Mid(nmDoc, InStrRev(nmDoc, ".") + 1)
        If Not tpDoc = "ini" Then CopiarArchivo archivo.Path, rutaDestinoFinal & "\" & archivo.Name

    Next archivo

    rs.Close
    rs2.Close
    
    ' Recursividad
    For Each subCarpeta In carpeta.SubFolders
        RecorrerRamaEmpleado Cedula, RutaBaseDoc, subCarpeta
    Next subCarpeta

End Sub
Private Sub CrearCarpetaSiNoExiste(ByVal ruta As String)

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If Not fso.FolderExists(ruta) Then
        If Not MODO_SIMULACION Then
            fso.CreateFolder ruta
        End If
    End If

End Sub
Private Sub CopiarArchivo(ByVal origen As String, _
                          ByVal destino As String)

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim db As New CDataAccess
    Dim cmp As Variant, val As Variant
    db.Initialize RedDataBase("BD_Empleados")

    cmp = Array("Numero_Documento", "Nombres", "Nombre_Archivo", "Fecha_Cargue", _
                            "Tipo_Archivo", "ID_Carpeta", "Nombre_Carpeta", "Ruta_Archivo")
    val = Array(nDoc, nmEmp, nmDoc, Now, tpDoc, cDIr, nmDIR, rtBDoc)

    If Not MODO_SIMULACION Then
        If Not fso.FileExists(destino) Then
           On Error Resume Next
            fso.CopyFile origen, destino, True
            db.TableName = "TB_DocumentosEmpleados"
            db.InsertRecord cmp, val
            Auditotia_Empleados "IMPORTACIONdoc", nDoc, "GESTION_DOCUMENTAL"
            On Error GoTo 0
        End If
    End If

End Sub



Sub PruebaJoin()
    Dim Numero_Documento As String
    Dim Paginas As MSForms.MultiPage
    Numero_Documento = "1059594832"
   updateEmpleado Numero_Documento, _
                                    Array(Array("Basicos", "TB_Basicos")), _
                                    Paginas, _
                                    Array(Array("Nombres", UCase("MIGUEL BECA")), _
                                    Array("Activo", True), _
                                    Array("Complete_Steps", 5), _
                                    Array("Status_Basicos", True), _
                                    Array("Status_Contacto", True), _
                                    Array("Status_Contrato", True), _
                                    Array("Status_Pago", True))
End Sub



