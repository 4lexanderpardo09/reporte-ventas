Attribute VB_Name = "APITreeViewControl"
Option Explicit

' ================================
' API
' ================================
Private Declare PtrSafe Function SendMessage Lib "user32" _
Alias "SendMessageA" (ByVal hWnd As LongPtr, _
                      ByVal wMsg As Long, _
                      ByVal wParam As LongPtr, _
                      ByVal lParam As LongPtr) As LongPtr

Private Const TVM_SETBKCOLOR As Long = &H111D
Private Const TVM_SETTEXTCOLOR As Long = &H111E
Private Const TVM_SETLINECOLOR As Long = &H111F

' ================================
' ESTILOS GENERALES
' ================================
Public Sub TV_SetStyle(tv As MSComctlLib.TreeView, _
                      Optional ByVal BackColor As Long = -1, _
                      Optional ByVal TextColor As Long = -1, _
                      Optional ByVal LineColor As Long = -1)

    If BackColor <> -1 Then SendMessage tv.hWnd, TVM_SETBKCOLOR, 0, BackColor
    If TextColor <> -1 Then SendMessage tv.hWnd, TVM_SETTEXTCOLOR, 0, TextColor
    If LineColor <> -1 Then SendMessage tv.hWnd, TVM_SETLINECOLOR, 0, LineColor

End Sub

' ================================
' ?? EXPANDIR / COLAPSAR
' ================================
Public Sub TV_ExpandAll(tv As MSComctlLib.TreeView)
    Dim nod As MSComctlLib.Node
    For Each nod In tv.Nodes
        nod.Expanded = True
    Next nod
End Sub

Public Sub TV_CollapseAll(tv As MSComctlLib.TreeView)
    Dim nod As MSComctlLib.Node
    For Each nod In tv.Nodes
        nod.Expanded = False
    Next nod
End Sub

' ================================
' ?? BUSCAR NODO
' ================================
Public Function TV_FindNode(tv As MSComctlLib.TreeView, ByVal Key As String) As MSComctlLib.Node
    On Error Resume Next
    Set TV_FindNode = tv.Nodes(Key)
End Function

' ================================
' ?? SELECCIONAR Y HACER FOCUS
' ================================
Public Sub TV_SelectNode(tv As MSComctlLib.TreeView, ByVal Key As String)
    
    Dim nod As MSComctlLib.Node
    Set nod = TV_FindNode(tv, Key)
    
    If Not nod Is Nothing Then
        Set tv.SelectedItem = nod
        nod.EnsureVisible
    End If
    
End Sub

' ================================
' ?? CHECKBOXES INTELIGENTES
' ================================
Public Sub TV_CheckChildren(ByVal nod As MSComctlLib.Node, ByVal Estado As Boolean)
    
    Dim child As MSComctlLib.Node
    
    Set child = nod.child
    
    Do While Not child Is Nothing
        
        child.Checked = Estado
        
        ' Recursivo
        Call TV_CheckChildren(child, Estado)
        
        Set child = child.Next
        
    Loop
    
End Sub

Public Sub TV_UpdateParentCheck(ByVal nod As MSComctlLib.Node)
    
    Dim parent As MSComctlLib.Node
    Dim child As MSComctlLib.Node
    Dim allChecked As Boolean
    
    Set parent = nod.parent
    
    If parent Is Nothing Then Exit Sub
    
    allChecked = True
    
    Set child = parent.child
    
    Do While Not child Is Nothing
        
        If child.Checked = False Then
            allChecked = False
            Exit Do
        End If
        
        Set child = child.Next
        
    Loop
    
    parent.Checked = allChecked
    
    ' Recursivo hacia arriba
    Call TV_UpdateParentCheck(parent)
    
End Sub

' ================================
' ?? ICONOS (IMAGELIST)
' ================================
Public Sub TV_SetIcons(tv As MSComctlLib.TreeView, imgList As MSComctlLib.ImageList)
    Set tv.ImageList = imgList
End Sub

Public Sub TV_SetNodeIcon(ByVal nod As MSComctlLib.Node, ByVal iconKey As String)
    nod.Image = iconKey
    nod.SelectedImage = iconKey
End Sub

' ================================
' ?? COLORES POR NODO (SIMULADO)
' ================================
Public Sub TV_SetNodeColor(ByVal nod As MSComctlLib.Node, ByVal colorHex As String)
    
    ' Simulación: prefijo visual (porque TreeView no soporta color por nodo)
    nod.Text = "¦ " & nod.Text
    
End Sub

' ================================
' ?? LIMPIAR TREE
' ================================
Public Sub TV_Clear(tv As MSComctlLib.TreeView)
    tv.Nodes.Clear
End Sub

' ================================
' ?? CARGA JERÁRQUICA GENERICA
' ================================
Public Sub TV_LoadFromRecordset(tv As MSComctlLib.TreeView, rs As Object, _
                               idField As String, _
                               textField As String, _
                               parentField As String)

    Dim ID As String
    Dim parentId As String
    Dim txt As String
    
    TV_Clear tv
    
    Do While Not rs.EOF
        
        ID = rs.Fields(idField).Value
        parentId = rs.Fields(parentField).Value
        txt = rs.Fields(textField).Value
        
        If parentId = "" Or parentId = "." Then
            tv.Nodes.Add , , ID, txt
        Else
            If Not TV_FindNode(tv, parentId) Is Nothing Then
                tv.Nodes.Add parentId, tvwChild, ID, txt
            Else
                tv.Nodes.Add , , ID, txt
            End If
        End If
        
        rs.MoveNext
        
    Loop
    
End Sub


