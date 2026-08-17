VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsPermisos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' --- Clase clsPermisos ---
Option Explicit
Private pPerfil As String
Private pModulo As String
Private pCategoria As String
Private pSubCategoria As String

' --- Propiedades ---
Public Property Let Perfil(ByVal vData As String)
    pPerfil = vData
End Property
Public Property Get Perfil() As String
    Perfil = pPerfil
End Property
Public Property Let Modulo(ByVal vData As String)
    pModulo = vData
End Property
Public Property Get Modulo() As String
    Modulo = pModulo
End Property
Public Property Let Categoria(ByVal vData As String)
    pCategoria = vData
End Property
Public Property Get Categoria() As String
    Categoria = pCategoria
End Property
Public Property Let SubCategoria(ByVal vData As String)
    pSubCategoria = vData
End Property
Public Property Get SubCategoria() As String
    SubCategoria = pSubCategoria
End Property

' --- Método: valida si tiene un permiso ---
Public Function ActivoPermiso(ByVal strPermiso As String) As Boolean
    Dim rs As ADODB.Recordset
    Dim SQL As String

    ' Consulta la tabla de permisos (ejemplo: TB_Permisos)
    SQL = "SELECT Activo FROM Perfiles_Permisos " & _
            "WHERE Perfil_Usuario = '" & pPerfil & "' " & _
            "AND  Modulo_Permiso = '" & pModulo & "' " & _
            "AND Categoria_Permiso = '" & pCategoria & "'" & _
            "AND SubCategoria_Permiso = '" & pSubCategoria & "'" & _
            "AND Permiso = '" & strPermiso & "'"

    Set rs = New ADODB.Recordset
    rs.Open SQL, Cnn_Usuarios, adOpenForwardOnly, adLockReadOnly
    
    If Not rs.EOF Then
        ActivoPermiso = (CBool(rs.Fields("Activo").Value))
    Else
        ActivoPermiso = False
    End If
    rs.Close
    Set rs = Nothing
    Cnn_Usuarios.Close
End Function


