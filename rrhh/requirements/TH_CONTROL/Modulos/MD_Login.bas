Attribute VB_Name = "MD_Login"

'---------------------------------------------------
' Validar el usuario ingresado
'---------------------------------------------------
Sub Validar_Usuario(Optional Err As Boolean)
Call BD_ConectarUsuarios
Dim buscar, Found, Cc, nm, LogData As String

If Login.Usuario = Empty Then
    GoTo Final
    Login.LB_LoginData = PublicVariants_SysVersion
End If

buscar = "'" & Login.Usuario & "'"
Found = Funcion_Look(buscar, Cnn_Usuarios, "Usuario", "Usuario", "TB_Usuarios")
Cc = Funcion_Look(buscar, Cnn_Usuarios, "Usuario", "Cedula", "TB_Usuarios")
nm = Funcion_Look(buscar, Cnn_Usuarios, "Usuario", "Nombres", "TB_Usuarios")


With Login
    If Not Found = "Sin Registros" Then
        .Usuario = Found
        LogData = Found & " | " & nm & " | " & PublicVariants_SysVersion
        Err = False
        .LB_LoginData = LogData
    Else
        MsgBox "Err. Usuario no existe.", vbCritical, "Usuario"
        .Usuario = Clear
        Err = True
        .LB_LoginData = PublicVariants_SysVersion
    End If
End With

Final:
Cnn_Usuarios.Close

End Sub

'---------------------------------------------------
' Validar contraseña del usuario  ingresado
'---------------------------------------------------
Sub Validar_Contraseña()
Call BD_ConectarUsuarios
Dim buscar, Found, Cc, nm, LogData, PerfilUsuario As String
Dim Match As Boolean, Cerrar As Boolean
Dim Tb As ListObject
Dim ws As Worksheet

Match = True
Cerrar = False

'--- Validar que los campos esten completos
With Login
    If .Usuario = Empty Then Match = False
    If .Contraseña = Empty Then Match = False
    
    If Not Match Then
        MsgBox "Err. Datos incompletos.", vbCritical, "Usuario"
        .Usuario.SetFocus
        GoTo Final
    End If
End With

'--- Realizar busqueda de datos del usuario
buscar = "'" & Login.Usuario & "'"
Found = Funcion_Look(buscar, Cnn_Usuarios, "Usuario", "Contraseña", "TB_Usuarios")
Cc = Funcion_Look(buscar, Cnn_Usuarios, "Usuario", "Cedula", "TB_Usuarios")
nm = Funcion_Look(buscar, Cnn_Usuarios, "Usuario", "Nombres", "TB_Usuarios")
PerfilUsuario = Funcion_Look(buscar, Cnn_Usuarios, "Usuario", "Perfil_Usuario", "TB_Usuarios")

'--- Validar que la contraseña sea correcta
If Not Found = Login.Contraseña Then
    MsgBox "Err. Contraseña incorrecta.", vbCritical, "Usuario"
    Login.Contraseña = Clear
    Login.Contraseña.SetFocus
    GoTo Final
End If

'--- Aplicar Usuario Activo
Set ws = ThisWorkbook.Sheets("Rutas")
Set Tb = ws.ListObjects("TB_Usuario")

With Tb
    .DataBodyRange(1, .ListColumns("Usuario_Activo").Index) = Login.Usuario
    .DataBodyRange(1, .ListColumns("Cedula").Index) = Cc
    .DataBodyRange(1, .ListColumns("Nombres").Index) = nm
    .DataBodyRange(1, .ListColumns("Perfil_Usuario").Index) = PerfilUsuario
End With
Set ws = Nothing

LogData = Login.Usuario & " | " & nm & " | " & PublicVariants_SysVersion
ThisWorkbook.Save

'--- Final
Cerrar = True
MsgBox "Bienvenido! " & nm, vbInformation, Login.Usuario

Final:
Cnn_Usuarios.Close
Set ws = Nothing
Set Tb = Nothing
If Cerrar Then
    Raiz.Show
    Unload Login
End If
End Sub
