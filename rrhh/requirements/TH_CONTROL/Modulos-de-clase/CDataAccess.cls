VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CDataAccess"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private cn As ADODB.Connection
Private cmd As ADODB.Command
Private mDBPath As String
Private mTable As String

'--------------------------------------------------------
' Inicializar conexión
'--------------------------------------------------------
Public Sub Initialize(DBPath As String)
    mDBPath = DBPath
    
    Set cn = New ADODB.Connection
    cn.ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & mDBPath & ";Persist Security Info=False;"
    cn.Open
End Sub

'--------------------------------------------------------
' Establecer tabla activa
'--------------------------------------------------------
Public Property Let TableName(ByVal Value As String)
    mTable = Value
End Property

Public Property Get TableName() As String
    TableName = mTable
End Property

'--------------------------------------------------------
' Crear comando base
'--------------------------------------------------------
Private Sub PrepareCommand()
    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = cn
    cmd.CommandType = adCmdText
End Sub

'--------------------------------------------------------
' Utilidad para agregar parámetros con tipo automático
'--------------------------------------------------------
Public Sub AddParam(ParamName As String, ParamValue As Variant)
    Dim p As ADODB.Parameter
    Dim t As DataTypeEnum
    Dim l As Long
    
    t = GetADOType(ParamValue)
    
    If Len(ParamValue) > 255 Then l = Len(ParamValue) Else l = 255
    
    Set p = cmd.CreateParameter(ParamName, t, adParamInput, l, ParamValue)
    cmd.Parameters.Append p
End Sub

'--------------------------------------------------------
' Convertir VarType VBA ? Tipo ADO
'--------------------------------------------------------
Private Function GetADOType(v As Variant) As DataTypeEnum
    
    Select Case VarType(v)
        Case vbInteger, vbLong
            GetADOType = adInteger
        
        Case vbSingle, vbDouble, vbDecimal
            GetADOType = adDouble
        
        Case vbDate
            GetADOType = adDate
        
        Case vbBoolean
            GetADOType = adBoolean
            
        Case vbString
            GetADOType = adVarWChar
        
        Case Else
            GetADOType = adVariant
    End Select
    
End Function

'--------------------------------------------------------
' INSERT parametrizado
'--------------------------------------------------------
Public Sub InsertRecord(Fields As Variant, Values As Variant)
    Dim SQL As String
    Dim i As Long
    Dim placeholders As String
    Dim fieldList As String
    
    PrepareCommand
    
    ' Construir SQL dinámico
    For i = LBound(Fields) To UBound(Fields)
        fieldList = fieldList & Fields(i) & ","
        placeholders = placeholders & "?,"
    Next i
    
    fieldList = Left(fieldList, Len(fieldList) - 1)
    placeholders = Left(placeholders, Len(placeholders) - 1)
    
    SQL = "INSERT INTO " & mTable & " (" & fieldList & ") VALUES (" & placeholders & ")"
    cmd.CommandText = SQL
    
    ' Agregar parámetros
    For i = LBound(Values) To UBound(Values)
        AddParam "p" & i, Values(i)
    Next i
    
    cmd.Execute
End Sub

'--------------------------------------------------------
' UPDATE parametrizado
'--------------------------------------------------------
Public Sub UpdateRecord(Fields As Variant, _
                        Values As Variant, _
                        WhereField As Variant, _
                        WhereValue As Variant)

    Dim SQL As String
    Dim i As Long
    Dim setPart As String
    Dim wherePart As String
    
    PrepareCommand

    '-----------------------------------------
    ' VALIDACIONES
    '-----------------------------------------
    
    If UBound(Fields) <> UBound(Values) Then
        Err.Raise vbObjectError + 2000, , "Fields y Values no coinciden"
    End If

    '-----------------------------------------
    ' ARMAR SET
    '-----------------------------------------
    
    For i = LBound(Fields) To UBound(Fields)
        setPart = setPart & Fields(i) & " = ?,"
    Next i
    
    setPart = Left(setPart, Len(setPart) - 1)

    '-----------------------------------------
    ' ARMAR WHERE (SIMPLE O MULTIPLE)
    '-----------------------------------------
    
    If IsArray(WhereField) Then
        
        If Not IsArray(WhereValue) Then
            Err.Raise vbObjectError + 2001, , "WhereValue debe ser array"
        End If
        
        If UBound(WhereField) <> UBound(WhereValue) Then
            Err.Raise vbObjectError + 2002, , "WhereField y WhereValue no coinciden"
        End If
        
        For i = LBound(WhereField) To UBound(WhereField)
            
            If i > LBound(WhereField) Then
                wherePart = wherePart & " AND "
            End If
            
            wherePart = wherePart & WhereField(i) & " = ?"
            
        Next i
        
    Else
    
        ' Caso simple (compatibilidad)
        wherePart = WhereField & " = ?"
        
    End If

    '-----------------------------------------
    ' SQL FINAL
    '-----------------------------------------
    
    SQL = "UPDATE " & mTable & " SET " & setPart & " WHERE " & wherePart
    cmd.CommandText = SQL

    '-----------------------------------------
    ' PARAMETROS SET
    '-----------------------------------------
    
    For i = LBound(Values) To UBound(Values)
        AddParam "p" & i, Values(i)
    Next i

    '-----------------------------------------
    ' PARAMETROS WHERE
    '-----------------------------------------
    
    If IsArray(WhereValue) Then
        
        For i = LBound(WhereValue) To UBound(WhereValue)
            AddParam "w" & i, WhereValue(i)
        Next i
        
    Else
        AddParam "where", WhereValue
    End If

    '-----------------------------------------
    ' EJECUTAR
    '-----------------------------------------
    
    cmd.Execute

End Sub

Public Sub UpdateRecord_V1(Fields As Variant, Values As Variant, WhereField As String, WhereValue As Variant)
    Dim SQL As String
    Dim i As Long
    Dim setPart As String
    
    PrepareCommand
    
    For i = LBound(Fields) To UBound(Fields)
        setPart = setPart & Fields(i) & " = ?,"
    Next i
    
    setPart = Left(setPart, Len(setPart) - 1)
    
    SQL = "UPDATE " & mTable & " SET " & setPart & " WHERE " & WhereField & " = ?"
    cmd.CommandText = SQL
    
    ' Parámetros SET
    For i = LBound(Values) To UBound(Values)
        AddParam "p" & i, Values(i)
    Next i
    
    ' Parámetro WHERE
    AddParam "where", WhereValue
    
    cmd.Execute
End Sub

'--------------------------------------------------------
' DELETE parametrizado
'--------------------------------------------------------
Public Sub DeleteRecord(WhereField As String, WhereValue As Variant)
    
    PrepareCommand
    
    cmd.CommandText = "DELETE FROM " & mTable & " WHERE " & WhereField & " = ?"
    
    AddParam "where", WhereValue
    
    cmd.Execute
End Sub

'--------------------------------------------------------
' SELECT parametrizado ? devuelve Recordset
'--------------------------------------------------------
Public Function SelectQuery(Optional WhereField As Variant = "", Optional WhereValue As Variant) As ADODB.Recordset
    Dim rs As New ADODB.Recordset
    
    PrepareCommand
    
    If WhereField = "" Then
        cmd.CommandText = "SELECT * FROM " & mTable
    Else
        cmd.CommandText = "SELECT * FROM " & mTable & " WHERE " & WhereField & " = ?"
        AddParam "where", WhereValue
    End If
    
    rs.Open cmd, , adOpenStatic, adLockReadOnly
    
    Set SelectQuery = rs
End Function

'--------------------------------------------------------
' Ejecutar SQL personalizado ? devuelve Recordset
'--------------------------------------------------------
Public Function ExecuteSQL(ByVal SQL As String, _
                           Optional CursorType As CursorTypeEnum = adOpenStatic, _
                           Optional LockType As LockTypeEnum = adLockReadOnly) _
                           As ADODB.Recordset

    Dim rs As New ADODB.Recordset

    PrepareCommand
    cmd.CommandText = SQL

    rs.Open cmd, , CursorType, LockType

    Set ExecuteSQL = rs

End Function

'--------------------------------------------------------
' Eliminar registros con varias condiciones
'--------------------------------------------------------
Public Sub DeleteWhere(WhereFields As Variant, WhereValues As Variant)

    Dim SQL As String
    Dim i As Long
    Dim wherePart As String
    
    If UBound(WhereFields) <> UBound(WhereValues) Then
        Err.Raise vbObjectError + 1001, , "Cantidad de campos y valores no coincide"
    End If
    
    PrepareCommand
    
    For i = LBound(WhereFields) To UBound(WhereFields)
        wherePart = wherePart & WhereFields(i) & " = ? AND "
    Next i
    
    wherePart = Left(wherePart, Len(wherePart) - 5) 'Quita AND
    
    SQL = "DELETE FROM " & mTable & " WHERE " & wherePart
    cmd.CommandText = SQL
    
    For i = LBound(WhereValues) To UBound(WhereValues)
        AddParam "w" & i, WhereValues(i)
    Next i
    
    cmd.Execute

End Sub

'--------------------------------------------------------
' Transacciones
'--------------------------------------------------------
Public Sub BeginTrans()
    cn.BeginTrans
End Sub
Public Sub CommitTrans()
    cn.CommitTrans
End Sub
Public Sub RollbackTrans()
    cn.RollbackTrans
End Sub

'--------------------------------------------------------
' Obtener estructura de tabla (sin datos)
'--------------------------------------------------------
Public Function GetTableSchema(ByVal TableName As String) As ADODB.Recordset

    Dim rs As New ADODB.Recordset
    
    PrepareCommand
    cmd.CommandText = "SELECT * FROM [" & TableName & "] WHERE 1=0"
    
    rs.Open cmd, , adOpenStatic, adLockReadOnly
    
    Set GetTableSchema = rs

End Function

'--------------------------------------------------------
' Cerrar conexión
'--------------------------------------------------------
Public Sub CloseBD()
    If Not cn Is Nothing Then
        If cn.State = adStateOpen Then cn.Close
    End If
    Set cn = Nothing
End Sub


