Attribute VB_Name = "mdlSQLFilters"
Option Explicit

' =========================================================
' Construye SQL dinámico reutilizable
' =========================================================
Public Function BuildDynamicSQL( _
    ByVal nmTable As String, _
    Optional ByVal camposSelect As Variant, _
    Optional ByVal camposBusqueda As Variant, _
    Optional ByVal valoresBusqueda As Variant, _
    Optional ByVal CoincidenciaExacta As Boolean = False, _
    Optional ByVal FechaIn As Variant, _
    Optional ByVal FechaFn As Variant, _
    Optional ByVal CampoFecha As String = "", _
    Optional ByVal SQLBase As String = "", _
    Optional ByVal AditioanalComand As String = "" _
) As String

    Dim SQL As String
    Dim i As Long
    Dim operador As String
    Dim valor As String
    Dim tieneWhere As Boolean
    
    ' =====================================================
    ' SQL BASE
    ' =====================================================
    
    If Trim(SQLBase) <> "" Then
        SQL = "SELECT * FROM (" & SQLBase & ") AS T WHERE 1=1"
    Else
    
        ' SELECT dinámico
        If IsMissing(camposSelect) Then
            SQL = "SELECT *"
        Else
            SQL = "SELECT " & Join(camposSelect, ", ")
        End If
'        SQL = Left(SQL, Len(SQL) - 1)
        SQL = SQL & " FROM " & nmTable & " WHERE 1=1"
    End If
    
    '--- FILTROS DINÁMICOS
    If Not IsMissing(camposBusqueda) Then
    
        If UBound(camposBusqueda) <> UBound(valoresBusqueda) Then
            Err.Raise vbObjectError + 5000, , _
                "CamposBusqueda y ValoresBusqueda deben tener igual tamaño."
        End If
        
        For i = LBound(camposBusqueda) To UBound(camposBusqueda)
        
            If Trim(CStr(valoresBusqueda(i))) <> "" Then
            
                valor = Trim(CStr(valoresBusqueda(i)))
                
                '--- LIKE automático
                
                If InStr(valor, "%") > 0 Or InStr(valor, "_") > 0 Then
                    operador = " LIKE "
                Else
                    
                    If CoincidenciaExacta Then
                        operador = " = "
                    Else
                        operador = " LIKE "
                        valor = "%" & valor & "%"
                    End If
                    
                End If
                
                '--- Construcción según tipo
                If IsDate(valoresBusqueda(i)) Then
                    SQL = SQL & _
                        " AND " & camposBusqueda(i) & operador & _
                        "'" & Format(CDate(valoresBusqueda(i)), "yyyy-mm-dd") & "'"
'                ElseIf IsNumeric(valoresBusqueda(i)) Then
'                    SQL = SQL & _
'                        " AND " & camposBusqueda(i) & operador & _
'                        valoresBusqueda(i)
                Else
                    SQL = SQL & _
                        " AND " & camposBusqueda(i) & operador & _
                        "'" & Replace(valor, "'", "''") & "'"
                End If
            End If
        Next i
    End If

    
    ' FILTRO FECHAS
    If Trim(CampoFecha) <> "" Then
        If Trim(CStr(FechaIn)) <> "" Then
            SQL = SQL & _
                " AND " & CampoFecha & _
                " >= #" & Format(CDate(FechaIn), "yyyy-mm-dd") & "#"
        End If
        If Trim(CStr(FechaFn)) <> "" Then
            SQL = SQL & _
                " AND " & CampoFecha & _
                " <= #" & Format(CDate(FechaFn), "yyyy-mm-dd") & "#"
        End If
    End If
    
    '--- Comando SQL adicional
    If AditioanalComand <> "" Then SQL = SQL & " " & AditioanalComand

    BuildDynamicSQL = SQL
End Function

Public Sub SQLFilterToListView( _
    ByRef db As CDataAccess, _
    ByRef lv As ListView, _
    ByVal nmTable As String, _
    Optional ByVal camposSelect As Variant, _
    Optional ByVal camposWidth As Collection, _
    Optional ByVal camposBusqueda As Variant, _
    Optional ByVal valoresBusqueda As Variant, _
    Optional ByVal CoincidenciaExacta As Boolean = False, _
    Optional ByVal FechaIn As Variant, _
    Optional ByVal FechaFn As Variant, _
    Optional ByVal CampoFecha As String = "", _
    Optional ByVal SQLBase As String = "", _
    Optional ByRef SQLFinal As String, _
    Optional ByVal loadColums As Boolean = False, _
    Optional ByVal AditioanalComand As String = "" _
)

    Dim rs As ADODB.Recordset
    
    '--- Construir SQL
    SQLFinal = BuildDynamicSQL( _
                    nmTable, _
                    camposSelect, _
                    camposBusqueda, _
                    valoresBusqueda, _
                    CoincidenciaExacta, _
                    FechaIn, _
                    FechaFn, _
                    CampoFecha, _
                    SQLBase, _
                    AditioanalComand)
    
'    Debug.Print SQLFinal
    
    '--- Ejecutar SQL
    Set rs = db.ExecuteSQL(SQLFinal)
    
    '--- Cargar ListView
    LoadRecordsetToListView rs, lv, loadColums, camposWidth
    '--- Limpiar
    
    SQLFinal = Left(SQLFinal, Len(SQLFinal) - Len(AditioanalComand))
    
    If Not rs Is Nothing Then
        If rs.State = adStateOpen Then rs.Close
    End If
    
    Set rs = Nothing

End Sub
Public Sub LoadRecordsetToListView( _
    ByRef rs As ADODB.Recordset, _
    ByRef lv As ListView, _
    Optional ByVal loadColums As Boolean = False, _
    Optional ByVal camposWidth As Collection _
)
    Dim itm As ListItem
    Dim i As Long
    
    With lv
        .ListItems.Clear
        If loadColums Then
            .ColumnHeaders.Clear
            For i = 1 To rs.Fields.Count
                .ColumnHeaders.Add , rs.Fields(i - 1).Name, rs.Fields(i - 1).Name, camposWidth(rs.Fields(i - 1).Name)
            Next i
        End If
        
        If rs.EOF Then Exit Sub
        rs.MoveFirst
        Do While Not rs.EOF
            Set itm = .ListItems.Add( _
                Text:=Nz(rs.Fields(0).Value, ""))
            For i = 1 To rs.Fields.Count - 1
                itm.ListSubItems.Add , , _
                    Nz(rs.Fields(i).Value, "")
            Next i
            rs.MoveNext
        Loop
    End With
End Sub

