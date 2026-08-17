Attribute VB_Name = "BaseDatos"
''' DECLARACION DE VARIABLES PUBLICAS PARA LA CONEXION A LA BASE DE DATOS
Public Cnn_Catalogos As ADODB.Connection
Public Cnn_Incapacidades As ADODB.Connection
Public Cnn_Ingresos As ADODB.Connection
Public Cnn_Licencias As ADODB.Connection
Public Cnn_Retiros As ADODB.Connection
Public Cnn_Suspensiones As ADODB.Connection
Public Cnn_Vacaciones As ADODB.Connection
Public Cnn_Empleados As ADODB.Connection
Public Cnn_Rutas As ADODB.Connection
Public Cnn_Usuarios As ADODB.Connection
    
Public RsFinal As ADODB.Recordset
      
Public RedAcceso As String
Public RedConection As String
      
      
'-------------------------------------------------------------------------------------------------------------------------------------------
' --- Nuevos Procedimientos | Actulizacion 2.2 Gestion Documental Empleados | Se Modifcan las conexiones CDataAcess
'-------------------------------------------------------------------------------------------------------------------------------------------
Public Sub RedAcCnn()
    Dim Tb As ListObject
    Set Tb = rutas.ListObjects("TB_Rutas")
        RedAcceso = Tb.DataBodyRange(1, Tb.ListColumns("Red").Index)
        RedConection = RedAcceso _
        & Tb.DataBodyRange(1, Tb.ListColumns("Ruta_Principal").Index)
    Set Tb = Nothing
End Sub

    
'--- Funcion para obtener la ruta de conexion a la base de datos
Function RedDataBase(nmBD As String)
Dim db As New CDataAccess
Dim rs As Recordset

Call RedAcCnn

db.Initialize RedConection
db.TableName = "TB_RutasBaseDatos"

Set rs = db.SelectQuery("Base_Datos", nmBD)

If Not rs.EOF Then
    RedDataBase = RedAcceso & rs.Fields("Ruta_Conexion")
Else
    RedDataBase = "Conection Error"
End If

db.CloseBD
End Function
    
Function RedImageBase(ByVal ImageList As String)
Dim db As New CDataAccess
Dim ws As Worksheet
Dim Tb As ListObject
Dim RedConection As String, RedAcceso As String
Dim rs As Recordset

Set Tb = rutas.ListObjects("TB_Rutas")

RedAcceso = Tb.DataBodyRange(1, Tb.ListColumns("Red").Index)
RedConection = Tb.DataBodyRange(1, Tb.ListColumns("Red").Index) _
& Tb.DataBodyRange(1, Tb.ListColumns("Ruta_Principal").Index)

db.Initialize RedConection
db.TableName = "TB_RutasImageList"

Set rs = db.SelectQuery("Image_List", ImageList)

If Not rs.EOF Then
    RedImageBase = RedAcceso & rs.Fields("Ruta_Conexion")
Else
    RedImageBase = "Conection Error"
End If

db.CloseBD
End Function
    
Sub temp()
    MsgBox RedDataBase("BD_Incapacidades")
End Sub
    
'***************************************************************************************************************************

''' PROCEDIMIENTOS PUBLICOS PARA ESTABLECER LAS CONEXIONES

'---------------------------------------------------------------------
' Conexion con la base de datos de las rutas de conexion
'---------------------------------------------------------------------
Sub BD_RutasAcceso()
Dim ws As Worksheet
Dim Tb As ListObject
Dim Root As String
    Set ws = ThisWorkbook.Sheets("Rutas")
    Set Tb = ws.ListObjects("TB_Rutas")
    Set Cnn_Rutas = New ADODB.Connection
    PublicVariants_RedConection = Tb.DataBodyRange(1, Tb.ListColumns("Red").Index)
    Root = PublicVariants_RedConection & Tb.DataBodyRange(1, Tb.ListColumns("Ruta_Principal").Index)
    
    With Cnn_Rutas
        .ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;" & _
        "Data Source=" & Root & ";" & _
        "Persist Security Info=false;"
        .Open
    End With

    Set ws = Nothing
    Set Tb = Nothing
End Sub


'---------------------------------------------------------
' Incapacidades - Conexion con la base de datos
'---------------------------------------------------------
Public Sub BD_ConectarIncapacidades()
    Call BD_RutasAcceso
    Dim Root, rta As String
    rta = Funcion_Look("'BD_Incapacidades'", Cnn_Rutas, "Base_Datos", "Ruta_Conexion", "TB_RutasBaseDatos")
    Root = PublicVariants_RedConection & rta
    
    Set Cnn_Incapacidades = New ADODB.Connection
    With Cnn_Incapacidades
        .ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;" & _
        "Data Source=" & Root & ";" & _
        "Persist Security Info=false;"
        .Open
    End With
    
    Cnn_Rutas.Close
End Sub

'---------------------------------------------------------
' Ingresos - Conexion con la base de datos
'---------------------------------------------------------

Public Sub BD_ConectarIngresos()
    Call BD_RutasAcceso
    Dim Root, rta As String
    rta = Funcion_Look("'BD_Ingresos'", Cnn_Rutas, "Base_Datos", "Ruta_Conexion", "TB_RutasBaseDatos")
    Root = PublicVariants_RedConection & rta
    
    Set Cnn_Ingresos = New ADODB.Connection
    With Cnn_Ingresos
        .ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;" & _
        "Data Source=" & Root & ";" & _
        "Persist Security Info=false;"
        .Open
    End With
    Cnn_Rutas.Close
End Sub


'---------------------------------------------------------
' Licencias - Conexion con la base de datos
'---------------------------------------------------------

Public Sub BD_ConectarLicencias()
    Call BD_RutasAcceso
    Dim Root, rta As String
    rta = Funcion_Look("'BD_Licencias'", Cnn_Rutas, "Base_Datos", "Ruta_Conexion", "TB_RutasBaseDatos")
    Root = PublicVariants_RedConection & rta
    
    Set Cnn_Licencias = New ADODB.Connection
    With Cnn_Licencias
        .ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;" & _
        "Data Source=" & Root & ";" & _
        "Persist Security Info=false;"
        .Open
    End With
    Cnn_Rutas.Close
End Sub


'---------------------------------------------------------
' Retiros - Conexion con la base de datos
'---------------------------------------------------------

Public Sub BD_ConectarRetiros()
    Call BD_RutasAcceso
    Dim Root, rta As String
    rta = Funcion_Look("'BD_Retiros'", Cnn_Rutas, "Base_Datos", "Ruta_Conexion", "TB_RutasBaseDatos")
    Root = PublicVariants_RedConection & rta
    
    Set Cnn_Retiros = New ADODB.Connection
    With Cnn_Retiros
        .ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;" & _
        "Data Source=" & Root & ";" & _
        "Persist Security Info=false;"
        .Open
    End With
    Cnn_Rutas.Close
End Sub

'---------------------------------------------------------
' Suspensiones - Conexion con la base de datos
'---------------------------------------------------------

Public Sub BD_ConectarSuspensiones()
    Call BD_RutasAcceso
    Dim Root, rta As String
    rta = Funcion_Look("'BD_Suspensiones'", Cnn_Rutas, "Base_Datos", "Ruta_Conexion", "TB_RutasBaseDatos")
    Root = PublicVariants_RedConection & rta
    
    Set Cnn_Suspensiones = New ADODB.Connection
    With Cnn_Suspensiones
        .ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;" & _
        "Data Source=" & Root & ";" & _
        "Persist Security Info=false;"
        .Open
    End With
    Cnn_Rutas.Close
End Sub

'---------------------------------------------------------
' Vacaciones - Conexion con la base de datos
'---------------------------------------------------------

Public Sub BD_ConectarVacaciones()
    Call BD_RutasAcceso
    Dim Root, rta As String
    rta = Funcion_Look("'BD_Vacaciones'", Cnn_Rutas, "Base_Datos", "Ruta_Conexion", "TB_RutasBaseDatos")
    Root = PublicVariants_RedConection & rta
    
    Set Cnn_Vacaciones = New ADODB.Connection
    With Cnn_Vacaciones
        .ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;" & _
        "Data Source=" & Root & ";" & _
        "Persist Security Info=false;"
        .Open
    End With
    Cnn_Rutas.Close
End Sub

'---------------------------------------------------------
' Empleados - Conexion con la base de datos
'---------------------------------------------------------

Public Sub BD_ConectarEmpleados()
    Call BD_RutasAcceso
    Dim Root, rta As String
    rta = Funcion_Look("'BD_Empleados'", Cnn_Rutas, "Base_Datos", "Ruta_Conexion", "TB_RutasBaseDatos")
    Root = PublicVariants_RedConection & rta

    Set Cnn_Empleados = New ADODB.Connection
    With Cnn_Empleados
        .ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;" & _
        "Data Source=" & Root & ";" & _
        "Persist Security Info=false;"
        .Open
    End With
    Cnn_Rutas.Close
End Sub


'---------------------------------------------------------
' Catalogos - Conexion con la base de datos
'---------------------------------------------------------
Public Sub BD_ConectarCatalogos()
    Call BD_RutasAcceso
    Dim Root, rta As String
    rta = Funcion_Look("'BD_Catalogos'", Cnn_Rutas, "Base_Datos", "Ruta_Conexion", "TB_RutasBaseDatos")
    Root = PublicVariants_RedConection & rta
    
    Set Cnn_Catalogos = New ADODB.Connection
    With Cnn_Catalogos
        .ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;" & _
        "Data Source=" & Root & ";" & _
        "Persist Security Info=false;"
        .Open
    End With
    Cnn_Rutas.Close
End Sub

'---------------------------------------------------------
' Usuarios - Conexion con la base de datos
'---------------------------------------------------------
Public Sub BD_ConectarUsuarios()
    Call BD_RutasAcceso
    Dim Root, rta As String
    rta = Funcion_Look("'BD_Usuarios'", Cnn_Rutas, "Base_Datos", "Ruta_Conexion", "TB_RutasBaseDatos")
    Root = PublicVariants_RedConection & rta
    
    Set Cnn_Usuarios = New ADODB.Connection
    With Cnn_Usuarios
        .ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;" & _
        "Data Source=" & Root & ";" & _
        "Persist Security Info=false;"
        .Open
    End With
    Cnn_Rutas.Close
End Sub


Public Sub Campos_Consolidado()
Set RsFinal = New ADODB.Recordset
'RsFinal.CursorLocation = adUseClient
With RsFinal
    .Fields.Append "Codigo_Novedad", adVarChar, 20
    .Fields.Append "Fecha_Registro", adDate
    .Fields.Append "Cedula", adVarChar, 20
    .Fields.Append "Nombres", adVarChar, 100
    .Fields.Append "Tipo_Novedad", adVarChar, 30
    .Fields.Append "Dias", adVariant, 3
    .Fields.Append "Fecha_Inicial", adDate
    .Fields.Append "Fecha_Final", adDate
    .Fields.Append "Nom_Novedad", adVarChar, 50
    .Fields.Append "Nom_Nomina", adVarChar, 50
    .Fields.Append "Cargo", adVarChar, 50
    .Fields.Append "Regional", adVarChar, 50
    .Fields.Append "Empresa", adVarChar, 50
    .Fields.Append "Observacion", adVarChar, 1000
    .Fields.Append "Estado_Novedad", adVarChar, 50
    .Fields.Append "Mes_Año", adVarChar, 50
    .Fields.Append "Fecha_Modifica", adDate
    .Open
End With
End Sub

'---------------------------------------------------------------------
' Consolidar las tablas de novedades
'---------------------------------------------------------------------
Public Sub Consolidar_Novedades(Optional wSQL As String, Optional Exclude As String)
Call BD_ConectarIncapacidades
Call BD_ConectarIngresos
Call BD_ConectarLicencias
Call BD_ConectarRetiros
Call BD_ConectarSuspensiones
Call BD_ConectarVacaciones

Dim rs As ADODB.Recordset
Dim SQL As String
Dim i, j, LsR As Long
Dim Cfein, Cfefn, TipDias, Nv, Nlq As String

ArrayTb = Array("TB_incapacidades", "TB_Ingresos", "TB_Licencias", "TB_Retiros", "TB_Suspensiones", "TB_Vacaciones")

Call Campos_Consolidado

Set rs = New ADODB.Recordset
Application.ScreenUpdating = False

For i = 0 To UBound(ArrayTb)
    Cfein = ""
    Cfefn = ""
    SQL = "SELECT * FROM " & ArrayTb(i) & wSQL

    If Not ArrayTb(i) = Exclude Then
        Select Case ArrayTb(i)
            Case "TB_incapacidades"
                rs.Open SQL, Cnn_Incapacidades, adOpenKeyset, adLockPessimistic
                Nv = "Nom_Novedad"
                Nlq = "Nom_Novedad"
                TipDias = 1
            Case "TB_Ingresos"
                rs.Open SQL, Cnn_Ingresos, adOpenKeyset, adLockPessimistic
                Cfein = "Fecha_Ingreso"
                Cfefn = "Fecha_Ingreso"
                Nv = "Nom_Novedad"
                Nlq = "Nom_Novedad"
                TipDias = 2
            Case "TB_Licencias"
                rs.Open SQL, Cnn_Licencias, adOpenKeyset, adLockPessimistic
                TipDias = 1
                Nv = "Nom_Novedad"
                Nlq = "Nom_Novedad"
            Case "TB_Retiros"
                rs.Open SQL, Cnn_Retiros, adOpenKeyset, adLockPessimistic
                Cfein = "Fecha_Retiro"
                Cfefn = "Fecha_Retiro"
                Nv = "Nom_Novedad"
                Nlq = "Nom_Liquidacion"
                TipDias = 2
            Case "TB_Suspensiones"
                rs.Open SQL, Cnn_Suspensiones, adOpenKeyset, adLockPessimistic
                TipDias = 1
                Nv = "Nom_Novedad"
                Nlq = "Nom_Novedad"
            Case "TB_Vacaciones"
                rs.Open SQL, Cnn_Vacaciones, adOpenKeyset, adLockPessimistic
                TipDias = 3
                Nv = "Nom_Nomina"
                Nlq = "Nom_Nomina"
        End Select
        
        If Cfein = "" Then Cfein = "Fecha_Inicial"
        If Cfefn = "" Then Cfefn = "Fecha_Final"
        If Not rs.EOF Then
            rs.MoveFirst
            Do While Not rs.EOF
                RsFinal.AddNew
                RsFinal.Fields("Codigo_Novedad").Value = Nz(rs.Fields("Codigo_Novedad"), "")
                RsFinal.Fields("Fecha_Registro").Value = Nz(rs.Fields("Fecha_Registro"), "")
                RsFinal.Fields("Cedula").Value = Nz(rs.Fields("Cedula"), "")
                RsFinal.Fields("Nombres").Value = Nz(rs.Fields("Nombres"), "")
                RsFinal.Fields("Tipo_Novedad").Value = Nz(rs.Fields("Tipo_Novedad"), "")
                RsFinal.Fields("Fecha_Inicial").Value = Nz(rs.Fields(Cfein), "")
                RsFinal.Fields("Fecha_Final").Value = Nz(rs.Fields(Cfefn), "")
                
                RsFinal.Fields("Nom_Novedad").Value = Nz(rs.Fields(Nv), "")
                RsFinal.Fields("Nom_Nomina").Value = Nz(rs.Fields(Nlq), "")
                
                RsFinal.Fields("Cargo").Value = Nz(rs.Fields("Cargo"), "")
                RsFinal.Fields("Regional").Value = Nz(rs.Fields("Regional"), "")
                RsFinal.Fields("Empresa").Value = Nz(rs.Fields("Empresa"), "")
                RsFinal.Fields("Observacion").Value = Nz(rs.Fields("Observacion"), "")
                RsFinal.Fields("Estado_Novedad").Value = Nz(rs.Fields("Estado_Novedad"), "")
                RsFinal.Fields("Mes_Año").Value = Nz(rs.Fields("Mes_Año"), "")
                RsFinal.Fields("Fecha_Modifica").Value = Nz(rs.Fields("Fecha_Modifica"), rs.Fields("Fecha_Registro"))
                RsFinal.Update
                
                Select Case TipDias
                    Case 1 ' --- Tiene el campo "Dias"
                        RsFinal.Fields("Dias").Value = Nz(rs.Fields("Dias"), 0)
                    Case 2 '--- No aplica días
                        RsFinal.Fields("Dias").Value = 0
                    Case 3 ' --- mas de un campo de días
                        RsFinal.Fields("Dias").Value = "D" & rs.Fields("Dias_Disfrutar") & "-C" & rs.Fields("Dias_Compensar")
                End Select
                rs.MoveNext
            Loop
        End If
        rs.Close
    End If
Next i

Application.ScreenUpdating = True

RsFinal.Sort = "Fecha_Registro DESC"

Cnn_Incapacidades.Close
Cnn_Ingresos.Close
Cnn_Licencias.Close
Cnn_Retiros.Close
Cnn_Suspensiones.Close
Cnn_Vacaciones.Close

End Sub

Sub Close_Connections()
On Error Resume Next
Cnn_Incapacidades.Close
Cnn_Ingresos.Close
Cnn_Licencias.Close
Cnn_Retiros.Close
Cnn_Suspensiones.Close
Cnn_Vacaciones.Close
Cnn_Catalogos.Close
Cnn_Empleados.Close
Cnn_Rutas.Close
On Error GoTo 0
End Sub

