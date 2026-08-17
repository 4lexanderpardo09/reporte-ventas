Attribute VB_Name = "Valiidaciones"
'----------------------------------------------------
' Incapacidades
'----------------------------------------------------
Sub Vacios_RegIncapacidades()
Dim ColorVacio As Variant
PublicVariants_ContadorUniversal = 0

ColorVacio = VBA.RGB(250, 248, 170)

With Registro_Incapacidades
    If .Cedula.Value = "" Then
        .Cedula.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .TipInca.Value = "" Then
        .TipInca.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .FechaIn.Value = "" Then
        .FechaIn.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .Dias.Value = "" Then
        .Dias.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If

End With

If PublicVariants_ContadorUniversal = 1 Then
    MsgBox "Por favor validar, hay " & PublicVariants_ContadorUniversal & " campo vacio.", vbExclamation, "Usuario"
ElseIf PublicVariants_ContadorUniversal > 1 Then
    MsgBox "Por favor validar, hay " & PublicVariants_ContadorUniversal & " campos vacios.", vbExclamation
Else
End If

End Sub

'----------------------------------------------------
' Ingresos
'----------------------------------------------------

Sub Vacios_RegIngresos()
Dim ColorVacio As Variant
PublicVariants_ContadorUniversal = 0

ColorVacio = VBA.RGB(250, 248, 170)

With Registro_Ingresos
    If .Cedula.Value = "" Then
        .Cedula.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .Nombre.Value = "" Then
        .Nombre.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .Empresa.Value = "" Then
        .Empresa.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .Cargo.Value = "" Then
        .Cargo.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .FechaIn.Value = "" Then
        .FechaIn.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .Regional.Value = "" Then
        .Regional.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
End With

If PublicVariants_ContadorUniversal = 1 Then
    MsgBox "Por favor validar, hay " & PublicVariants_ContadorUniversal & " campo vacio.", vbExclamation
ElseIf PublicVariants_ContadorUniversal > 1 Then
    MsgBox "Por favor validar, hay " & PublicVariants_ContadorUniversal & " campos vacios.", vbExclamation
Else
End If

End Sub

Sub Validacion_VaciosLicencias()
Dim ColorVacio As Variant
PublicVariants_ContadorUniversal = 0

ColorVacio = VBA.RGB(250, 248, 170)

With Registro_Licencias
    If .Cedula.Value = "" Then
        .Cedula.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .Dias.Value = "" Then
        .Dias.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .FechaIn.Value = "" Then
        .FechaIn.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .FechaFn.Value = "" Then
        .FechaFn.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .TipLicencia.Value = "" Then
        .TipLicencia.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    
End With

If PublicVariants_ContadorUniversal = 1 Then
    MsgBox "Por favor validar, hay " & PublicVariants_ContadorUniversal & " campo vacio.", vbExclamation, "Usuario"
ElseIf PublicVariants_ContadorUniversal > 1 Then
    MsgBox "Por favor validar, hay " & PublicVariants_ContadorUniversal & " campos vacios.", vbExclamation, "Usuario"
Else
End If

End Sub

Sub Validacion_VaciosRetiros()
Dim ColorVacio As Variant
PublicVariants_ContadorUniversal = 0

ColorVacio = VBA.RGB(250, 248, 170)

With Registro_Retiros
    If .Cedula.Value = "" Then
        .Cedula.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .FechaFn.Value = "" Then
        .FechaFn.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .TipRetiro.Value = "" Then
        .TipRetiro.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    
End With

If PublicVariants_ContadorUniversal = 1 Then
    MsgBox "Por favor validar, hay " & PublicVariants_ContadorUniversal & " campo vacio.", vbExclamation
ElseIf PublicVariants_ContadorUniversal > 1 Then
    MsgBox "Por favor validar, hay " & PublicVariants_ContadorUniversal & " campos vacios.", vbExclamation
Else
End If

End Sub

Sub Validacion_VaciosSuspensiones()
Dim ColorVacio As Variant
PublicVariants_ContadorUniversal = 0

ColorVacio = VBA.RGB(250, 248, 170)

With Registro_Suspensiones
    If .Cedula.Value = "" Then
        .Cedula.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .Dias.Value = "" Then
        .Dias.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .FechaIn.Value = "" Then
        .FechaIn.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .FechaFn.Value = "" Then
        .FechaFn.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    
End With

If PublicVariants_ContadorUniversal = 1 Then
    MsgBox "Por favor validar, hay " & PublicVariants_ContadorUniversal & " campo vacio.", vbExclamation
ElseIf PublicVariants_ContadorUniversal > 1 Then
    MsgBox "Por favor validar, hay " & PublicVariants_ContadorUniversal & " campos vacios.", vbExclamation
Else
End If

End Sub

Sub Validacion_VaciosVacaciones()
Dim ColorVacio As Variant
PublicVariants_ContadorUniversal = 0

ColorVacio = VBA.RGB(250, 248, 170)

With Registro_Vacaciones
    If .Cedula.Value = "" Then
        .Cedula.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .DiasIn.Value = "" Then
        .DiasIn.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .DiasFn.Value = "" Then
        .DiasFn.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .FechaIn.Value = "" Then
        .FechaIn.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .FechaFn.Value = "" Then
        .FechaFn.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    If .Periodo.Value = "" Then
        .Periodo.BackColor = ColorVacio
        PublicVariants_ContadorUniversal = PublicVariants_ContadorUniversal + 1
    End If
    
End With

If PublicVariants_ContadorUniversal = 1 Then
    MsgBox "Por favor validar, hay " & PublicVariants_ContadorUniversal & " campo vacio.", vbExclamation
ElseIf PublicVariants_ContadorUniversal > 1 Then
    MsgBox "Por favor validar, hay " & PublicVariants_ContadorUniversal & " campos vacios.", vbExclamation
Else
End If

End Sub

'-------------------------------------------
' Validaciones númericas
'-------------------------------------------
Function Validacion_SoloNumero(Numero As Variant)

Dim caracter As Variant
Dim Largo As Integer
Dim i As Integer
On Error Resume Next
Largo = Len(Numero)
    
For i = 1 To Largo
    caracter = Mid(CStr(Numero), i, 1)
    If caracter <> "" Then
        If caracter < Chr(48) Or caracter > Chr(57) Then
            If caracter = "." Then _
                Numero = Replace(Numero, caracter, ".") Else Numero = Replace(Numero, caracter, "")
            Validacion_SoloNumero = Numero
        End If
    End If
Next i
    
Validacion_SoloNumero = Numero

End Function

Public Function Validacion_ValideEmail(ByVal Email As String) As Boolean
    
    Dim oReg As Object
    
    ' Limpieza básica
    Email = Trim(Email)
    
    ' Vacío no es válido
    If Len(Email) = 0 Then
        Validacion_ValideEmail = False
        Exit Function
    End If
    
    Set oReg = CreateObject("VBScript.RegExp")
    
    With oReg
        .Pattern = "^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$"
        .IgnoreCase = True
        .Global = False
    End With
    
    Validacion_ValideEmail = oReg.Test(Email)
    
    Set oReg = Nothing

End Function


