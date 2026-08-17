Attribute VB_Name = "Manejo_Datos"
'--------------------------------------------------------------
' Crear codigo unico automatico para las novedades
'--------------------------------------------------------------

Public Function GenerarCodigo_Novedad(ByVal TipoNovedad As String) As String
    Dim rs As ADODB.Recordset
    Dim Abreviacion As String, SQL As String
    Dim cn As ADODB.Connection
    Dim nmDB As String, nmTB As String
    Dim db As New CDataAccess
    
    Set rs = New ADODB.Recordset
    
    Select Case TipoNovedad
        Case "INCAPACIDADES" ' INCAPACIDADES
            nmDB = "BD_Incapacidades"
            nmTB = "TB_Incapacidades"
            Abreviacion = "INC_"
        
        Case "INGRESOS" ' INGRESOS
            nmDB = "BD_Ingresos"
            nmTB = "TB_Ingresos"
            Abreviacion = "ING_"
            
        Case "LICENCIAS"  ' LICENCIAS
            nmDB = "BD_Licencias"
            nmTB = "TB_Licencias"
            Abreviacion = "LIC_"
            
        Case "RETIROS" ' RETIROS
            nmDB = "BD_Retiros"
            nmTB = "TB_Retiros"
            Abreviacion = "RET_"
            
        Case "SUSPENSIONES" ' SUSPENSIONES
            nmDB = "BD_Suspensiones"
            nmTB = "TB_Suspensiones"
            Abreviacion = "SUS_"
            
        Case "VACACIONES"
            nmDB = "BD_Vacaciones"
            nmTB = "TB_Vacaciones"
            Abreviacion = "VAC_"
            
    End Select

    db.Initialize RedDataBase(nmDB)
    SQL = "SELECT TOP 1 Codigo_Novedad FROM " & nmTB & " ORDER BY Fecha_Registro DESC"

    Set rs = db.ExecuteSQL(SQL)

    Dim Numero As Long, i As Long, j As Long, Posicion As Long, UltimaFila As Long, der As Long, Maximo As Long, NumCeros As Long, LsR As Long
    Dim Dato As String

    Dato = rs.Fields(0).Value
    Posicion = InStr(Dato, "_")
    If Posicion > 0 Then
        der = Len(Dato) - Posicion
        Numero = CLng(Right(Dato, der))
        Maximo = Numero + 1

    End If

    NumCeros = Application.max(0, 5 - Len(CStr(Maximo)))
    
    If Len(CStr(Maximo)) <= 5 Then
        GenerarCodigo_Novedad = Abreviacion & String(NumCeros, "0") & Maximo
    Else
        GenerarCodigo_Novedad = Abreviacion & Maximo
    End If
    
    db.CloseBD
    Set rs = Nothing

End Function

