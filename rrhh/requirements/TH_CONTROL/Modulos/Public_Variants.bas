Attribute VB_Name = "Public_Variants"
Public PublicVariants_ContadorUniversal As Long
Public PublicVariants_TipoRegistro As String
Public PublicVariants_TipNovedad As String
Public PublicVariants_CodigoUnico As String
Public PublicVariants_RedConection As String
Public Const PublicVariants_PasswordEliminarNv As String = "900333755"
Public Const PublicVariants_PasswordSheet As String = "Mabeca*2025/1059594832"
Public Const PublicVariants_SysVersion As String = "Version 1.0"
Public PublicVariants_UsuarioActivo As String
Public PublicVariants_NmUsuarioActivo As String
Public PublicVariants_PerfilUsuarioActivo As String
Public PublicVariants_Condicional As String
Public PublicVariants_BDRootConection As String
Public ActivePerm As clsPermisos
Public PublicVariants_TempValue As String
Public PublicVariants_TempBoolean As Boolean
Public PublicVariants_TempString As String

Public Sub Usuario_Activo()
    Dim ws As Worksheet
    Dim Tb As ListObject
    Set ws = ThisWorkbook.Sheets("Rutas")
    Set Tb = ws.ListObjects("TB_Usuario")
        PublicVariants_UsuarioActivo = Tb.DataBodyRange(1, Tb.ListColumns("Usuario_Activo").Index)
        PublicVariants_NmUsuarioActivo = Tb.DataBodyRange(1, Tb.ListColumns("Nombres").Index)
        PublicVariants_PerfilUsuarioActivo = Tb.DataBodyRange(1, Tb.ListColumns("Perfil_Usuario").Index)
    Set ws = Nothing
    Set Tb = Nothing
End Sub

