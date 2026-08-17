VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CAdvancedGrid"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' =========================================================
' CAdvancedGrid
' Motor visual reutilizable para ERP VBA
' =========================================================

' =========================================================
' CONTROLES
' =========================================================
Private WithEvents mLV As MSComctlLib.ListView
Attribute mLV.VB_VarHelpID = -1

Private mHeaderFrame As MSForms.Frame
Private mDataFrame As MSForms.Frame
Private mGridFrame As MSForms.Frame


' =========================================================
' CONFIG
' =========================================================
Private mColumns As Collection
Private mHeaderLabels As Collection
Private mHeaderHandlers As Collection

Private mRowHeight As Long
Private mHeaderHeight As Long
Private mFrameHeaderHeight As Long

' =========================================================
' SORT
' =========================================================
Private mSortColumn As Long
Private mSortAscending As Boolean

' =========================================================
' COLORES GRID
' =========================================================
Private mBackColor As Long
Private mForeColor As Long

' =========================================================
' COLORES HEADER
' =========================================================
Private mHeaderBackColor As Long
Private mHeaderForeColor As Long
Private mHeaderBorderColor As Long

' =========================================================
' SELECCIÓN
' =========================================================
Private mSelectedBackColor As Long
Private mSelectedForeColor As Long

Private mZebra As Boolean

' =========================================================
' SQL ENGINE
' =========================================================
Private mDB As CDataAccess
Private mTable As String
Private mSQLBase As String
Private mAdditionalCommand As String

Private mFilterTextBoxes As Collection
Private mFilterHandlers As Collection

Private mEnableFilters As Boolean
Private mFiltersVisible As Boolean

' =========================================================
' COLORES HEADER FILTERS
' =========================================================
Private mFilterBackColor As Long
Private mFilterForeColor As Long
Private mFilterBorderColor As Long

' =========================================================
' INICIALIZACIÓN
' =========================================================
Private Sub Class_Initialize()

    Set mColumns = New Collection
    Set mHeaderLabels = New Collection
    Set mHeaderHandlers = New Collection

    mRowHeight = 20
    mHeaderHeight = 24

    ' GRID
    mBackColor = RGB(250, 250, 250)
    mForeColor = RGB(40, 40, 40)

    ' HEADERS
    mHeaderBackColor = RGB(45, 45, 48)
    mHeaderForeColor = RGB(255, 255, 255)

    ' BORDES
    mHeaderBorderColor = RGB(180, 180, 180)

    ' SELECCIÓN
    mSelectedBackColor = RGB(0, 120, 215)
    mSelectedForeColor = RGB(255, 255, 255)
    
    ' SQL FILTERS
    Set mFilterTextBoxes = New Collection
    Set mFilterHandlers = New Collection

    mEnableFilters = True
    mFiltersVisible = True

    mFilterBackColor = vbWhite
    mFilterForeColor = vbBlack
    mFilterBorderColor = 14277081


    mSortColumn = 0
    mSortAscending = True

    mZebra = True

End Sub

' =========================================================
' PROPIEDADES
' =========================================================
Public Property Let HeaderBackColor(ByVal Value As Long)
    mHeaderBackColor = Value
End Property
Public Property Let HeaderForeColor(ByVal Value As Long)
    mHeaderForeColor = Value
End Property
Public Property Let HeaderBorderColor(ByVal Value As Long)
    mHeaderBorderColor = Value
End Property
Public Property Let BackColor(ByVal Value As Long)
    mBackColor = Value
End Property
Public Property Let ForeColor(ByVal Value As Long)
    mForeColor = Value
End Property
Public Property Let FilterBackColor(ByVal Value As Long)
    mFilterBackColor = Value
End Property
Public Property Let FilterBorderColor(ByVal Value As Long)
    mFilterBorderColor = Value
End Property
Public Property Let FilterForeColor(ByVal Value As Long)
    mFilterForeColor = Value
End Property
' =========================================================
' FILTERS VISIBLE
' =========================================================
Public Property Get FiltersVisible() As Boolean
    FiltersVisible = mFiltersVisible
End Property
Public Property Let FiltersVisible(ByVal Value As Boolean)
    If Value Then
        ShowFilters
    Else
        HideFilters
    End If
End Property
' =========================================================
' ENABLE FILTERS
' =========================================================
Public Property Let EnableFilters(ByVal Value As Boolean)
    mEnableFilters = Value
End Property

Public Property Get EnableFilters() As Boolean
    EnableFilters = mEnableFilters
End Property

' =========================================================
' INICIALIZAR GRID
' =========================================================
Public Sub Initialize( _
    ByRef lv As MSComctlLib.ListView, _
    ByRef fraHeader As MSForms.Frame, _
    ByRef frmData As MSForms.Frame, _
    ByRef frmGrid As MSForms.Frame)

    Set mLV = lv
    Set mHeaderFrame = fraHeader
    Set mDataFrame = frmData
    Set mGridFrame = frmGrid
    
    mFrameHeaderHeight = mHeaderFrame.Height
    mHeaderHeight = mFrameHeaderHeight + 2

    ConfigureListView

End Sub
Public Sub CloseGrid()
    
    ClearHeaders
    mHeaderFrame.Height = mFrameHeaderHeight
    mDataFrame.Top = mHeaderFrame.Top + mHeaderFrame.Height
    mLV.ListItems.Clear
    
End Sub
' =========================================================
' CONFIGURAR LISTVIEW
' =========================================================
Private Sub ConfigureListView()

    With mLV

        .View = lvwReport
        .FullRowSelect = True
        .Gridlines = True
        .HideColumnHeaders = True

        .BackColor = mBackColor
        .ForeColor = mForeColor

    End With

End Sub

' =========================================================
' AGREGAR COLUMNA
' =========================================================
Public Sub AddColumn( _
    ByVal Key As String, _
    ByVal Caption As String, _
    ByVal Width As Long)

    Dim colData(0 To 2) As Variant

    colData(0) = Key
    colData(1) = Caption
    colData(2) = Width

    mColumns.Add colData

End Sub

' =========================================================
' BUILD HEADERS
' =========================================================
Public Sub BuildHeaders()

    Dim i As Long

    Dim lbl As MSForms.Label
    Dim txt As MSForms.TextBox

    Dim hdr As CGridHeader
    Dim flt As CGridFilter

    Dim col As Variant

    Dim posX As Long
    Dim sumWcols As Long

    posX = 0
    sumWcols = 0

    ClearHeaders

    For i = 1 To mColumns.Count

        col = mColumns(i)

        ' =====================================================
        ' HEADER
        ' =====================================================
        Set lbl = mHeaderFrame.controls.Add("Forms.Label.1")

        With lbl

            .Caption = col(1)

            .Left = posX
            .Top = 0

            .Width = col(2)
            
            If mEnableFilters Then .Height = (mHeaderHeight / 2) - 2 Else .Height = mHeaderHeight
            
            .BackColor = mHeaderBackColor
            .ForeColor = mHeaderForeColor

            .BorderStyle = fmBorderStyleSingle
            .BorderColor = mHeaderBorderColor

            .TextAlign = fmTextAlignCenter

'            .Font.Bold = True
            .Font.Name = "Segoe UI"
            .Font.Size = 8

        End With

        mHeaderLabels.Add lbl

        ' =====================================================
        ' EVENTOS HEADER
        ' =====================================================
        Set hdr = New CGridHeader

        hdr.Initialize lbl, Me, i

        mHeaderHandlers.Add hdr

        ' =====================================================
        ' FILTER
        ' =====================================================
        If mEnableFilters Then

            Set txt = mHeaderFrame.controls.Add("Forms.TextBox.1")

            With txt

                .Left = posX
                .Top = lbl.Top + lbl.Height

                .Width = col(2)
                .Height = mHeaderHeight / 2

                .Font.Name = "Segoe UI"
                .Font.Size = 8

                .BorderStyle = fmBorderStyleSingle
                .SpecialEffect = fmSpecialEffectFlat

                .Tag = col(0)

                .BackColor = mFilterBackColor
                .BorderColor = mFilterBorderColor
                .ForeColor = mFilterForeColor
                
            End With

            mFilterTextBoxes.Add txt

            Set flt = New CGridFilter

            flt.Initialize txt, Me

            mFilterHandlers.Add flt

        End If

        posX = posX + col(2)
        sumWcols = sumWcols + col(2)

    Next i

    sumWcols = sumWcols + 2

    mHeaderFrame.Width = sumWcols + 1
    mDataFrame.Width = sumWcols

    mGridFrame.ScrollBars = fmScrollBarsHorizontal
    mGridFrame.ScrollWidth = sumWcols

End Sub
Public Sub BuildHeaders_version1()

    Dim i As Long
    Dim lbl As MSForms.Label
    Dim hdr As CGridHeader

    Dim col As Variant
    Dim posX As Long
    Dim sumWcols As Long

    posX = 0
    sumWcols = 0

    ClearHeaders

    For i = 1 To mColumns.Count

        col = mColumns(i)

        Set lbl = mHeaderFrame.controls.Add("Forms.Label.1")

        With lbl

            .Caption = col(1)

            .Left = posX
            .Top = -1

            .Width = CLng(col(2))
            .Height = mHeaderHeight

            .BackColor = mHeaderBackColor
            .ForeColor = mHeaderForeColor

            .BorderStyle = fmBorderStyleSingle
            .BorderColor = mHeaderBorderColor

            .TextAlign = fmTextAlignCenter

            .Font.Bold = True

            .MousePointer = fmMousePointerDefault

        End With

        mHeaderLabels.Add lbl

        ' =====================================================
        ' EVENTOS HEADER
        ' =====================================================
        Set hdr = New CGridHeader

        hdr.Initialize _
            lbl, _
            Me, _
            i

        mHeaderHandlers.Add hdr

        posX = posX + CLng(col(2))
        sumWcols = sumWcols + CLng(col(2))

    Next i

    sumWcols = sumWcols + 2

    mHeaderFrame.Width = sumWcols + 1
    mDataFrame.Width = sumWcols

    mGridFrame.ScrollBars = fmScrollBarsHorizontal
    mGridFrame.ScrollWidth = sumWcols

End Sub


' =========================================================
' LIMPIAR HEADERS
' =========================================================
Private Sub ClearHeaders()

    Dim i As Long

    On Error Resume Next

    For i = mHeaderFrame.controls.Count - 1 To 0 Step -1

        mHeaderFrame.controls.Remove _
            mHeaderFrame.controls(i).Name

    Next i

    On Error GoTo 0

    Set mHeaderLabels = New Collection
    Set mHeaderHandlers = New Collection
    Set mFilterTextBoxes = New Collection
    
End Sub

' =========================================================
' BUILD COLUMNS
' =========================================================
Public Sub BuildColumns()

    Dim i As Long
    Dim col As Variant
    Dim sumWcols As Long

    mLV.ColumnHeaders.Clear

    For i = 1 To mColumns.Count

        col = mColumns(i)

        mLV.ColumnHeaders.Add _
            , _
            CStr(col(0)), _
            CStr(col(1)), _
            CLng(col(2))

        sumWcols = sumWcols + CLng(col(2))

    Next i

    sumWcols = sumWcols + 2

    mLV.Width = sumWcols

End Sub

' =========================================================
' CLICK HEADER
' =========================================================
Public Sub HeaderClick(ByVal ColumnIndex As Long)

    Dim i As Long
    Dim lbl As MSForms.Label
    Dim txt As String

    If mSortColumn = ColumnIndex Then

        mSortAscending = Not mSortAscending

    Else

        mSortColumn = ColumnIndex
        mSortAscending = True

    End If

    For i = 1 To mHeaderLabels.Count

        Set lbl = mHeaderLabels(i)

        txt = CStr(mColumns(i)(1))

        If i = mSortColumn Then

            If mSortAscending Then
                txt = txt & "   " & ChrW(&H25BC)
            Else
                txt = txt & "   " & ChrW(&H25B2)
            End If

        End If

        lbl.Caption = txt

    Next i

    SortListView

End Sub

' =========================================================
' SORT LISTVIEW
' =========================================================
Private Sub SortListView()

    With mLV

        .SortKey = mSortColumn - 1

        If mSortAscending Then
            .SortOrder = lvwAscending
        Else
            .SortOrder = lvwDescending
        End If

        .Sorted = True

    End With

End Sub

' =========================================================
' RESIZE COLUMN
' =========================================================
Public Sub ResizeColumn( _
    ByVal ColumnIndex As Long, _
    ByVal NewWidth As Long)

    Dim i As Long
    Dim posX As Long
    Dim sumW As Long

    If NewWidth < 30 Then NewWidth = 30

    ' =====================================================
    ' ACTUALIZAR COLLECTION
    ' =====================================================
    Dim arr As Variant

    arr = mColumns(ColumnIndex)

    arr(2) = CLng(NewWidth)

    SetColumnData ColumnIndex, arr

    ' =====================================================
    ' REDIBUJAR
    ' =====================================================
    posX = 0

    For i = 1 To mColumns.Count

        arr = mColumns(i)

        With mHeaderLabels(i)
            .Left = posX
            .Width = CLng(arr(2))
        End With
        
        If mEnableFilters Then
            With mFilterTextBoxes(i)
                .Left = posX
                .Width = CLng(arr(2))
            End With
        End If
        
        mLV.ColumnHeaders(i).Width = CLng(arr(2))

        posX = posX + CLng(arr(2))
        sumW = sumW + CLng(arr(2))

    Next i

    mHeaderFrame.Width = sumW
    mDataFrame.Width = sumW
    mLV.Width = sumW

    mGridFrame.ScrollWidth = sumW

End Sub

' =========================================================
' AUTOSIZE COLUMN
' =========================================================
Public Sub AutoSizeColumn(ByVal ColumnIndex As Long)

    Dim itm As ListItem
    Dim maxLen As Long
    Dim txt As String
    Dim newW As Long

    maxLen = Len(CStr(mColumns(ColumnIndex)(1)))

    For Each itm In mLV.ListItems

        If ColumnIndex = 1 Then
            txt = itm.Text
        Else

            If itm.ListSubItems.Count >= ColumnIndex - 1 Then
                txt = itm.ListSubItems(ColumnIndex - 1)
            Else
                txt = ""
            End If

        End If

        If Len(txt) > maxLen Then
            maxLen = Len(txt)
        End If

    Next itm

    newW = (maxLen * 7) + 25

    ResizeColumn ColumnIndex, newW

End Sub

' =========================================================
' ACTUALIZA ARRAY DENTRO COLLECTION
' =========================================================
Private Sub SetColumnData( _
    ByVal Index As Long, _
    ByVal arr As Variant)

    Dim tmp As New Collection
    Dim i As Long

    For i = 1 To mColumns.Count

        If i = Index Then
            tmp.Add arr
        Else
            tmp.Add mColumns(i)
        End If

    Next i

    Set mColumns = tmp

End Sub

' =========================================================
' LOAD RECORDSET
' =========================================================
Public Sub LoadRecordset(ByRef rs As ADODB.Recordset)

    Dim itm As ListItem
    Dim i As Long

    mLV.ListItems.Clear

    If rs.EOF Then Exit Sub

    rs.MoveFirst

    Do While Not rs.EOF

        Set itm = mLV.ListItems.Add( _
            Text:=Nz(rs.Fields(0).Value, ""))

        For i = 1 To rs.Fields.Count - 1

            itm.ListSubItems.Add _
                , _
                , _
                Nz(rs.Fields(i).Value, "")

        Next i

        rs.MoveNext

    Loop

End Sub

' =========================================================
' BIND SQL
' =========================================================
Public Sub BindSQL( _
    ByRef nmDB As String, _
    ByVal TableName As String, _
    Optional ByVal SQLBase As String = "", _
    Optional ByVal AdditionalCommand As String = "")

    Dim db As New CDataAccess
    db.Initialize RedDataBase(nmDB)
    Set mDB = db

    mTable = TableName
    mSQLBase = SQLBase
    mAdditionalCommand = AdditionalCommand

End Sub

' =========================================================
' APPLY FILTERS
' =========================================================
Public Sub ApplyFilters()
    Dim campos() As String
    Dim valores() As String
    Dim i As Long
    Dim txt As MSForms.TextBox
    Dim SQL As String
    Dim rs As ADODB.Recordset

    ReDim campos(0 To mFilterTextBoxes.Count - 1)
    ReDim valores(0 To mFilterTextBoxes.Count - 1)

    For i = 1 To mFilterTextBoxes.Count

        Set txt = mFilterTextBoxes(i)

        campos(i - 1) = txt.Tag
        valores(i - 1) = txt.Text

    Next i

    SQL = BuildDynamicSQL( _
            mTable, _
            Empty, _
            campos, _
            valores, _
            False, _
            Empty, _
            Empty, _
            "", _
            mSQLBase, _
            mAdditionalCommand)

    Set rs = mDB.ExecuteSQL(SQL)

    LoadRecordset rs

    If rs.State = adStateOpen Then rs.Close

    Set rs = Nothing

End Sub
' =========================================================
' SHOW FILTERS
' =========================================================
Public Sub ShowFilters()
    Dim i As Long
    If mEnableFilters = False Then Exit Sub
    For i = 1 To mHeaderLabels.Count
        ' HEADER
        With mHeaderLabels(i)
            .Top = 0
            .Height = mHeaderHeight / 2
        End With

        ' FILTER
        With mFilterTextBoxes(i)
            .Visible = True
            .Top = mHeaderLabels(i).Height
            .Height = mHeaderHeight / 2
        End With
    Next i
    
    mHeaderFrame.Height = mHeaderHeight
    mDataFrame.Top = mHeaderFrame.Top + mHeaderFrame.Height
    
    mFiltersVisible = True

End Sub
' =========================================================
' HIDE FILTERS
' =========================================================
Public Sub HideFilters()
    Dim i As Long
    If mEnableFilters = False Then Exit Sub
    For i = 1 To mHeaderLabels.Count
        ' HEADER
        With mHeaderLabels(i)
            .Top = -1
            .Height = mHeaderHeight + 1
        End With
        ' FILTER
        mFilterTextBoxes(i).Visible = False
    Next i
    mHeaderFrame.Height = mHeaderHeight / 2
    mDataFrame.Top = mHeaderFrame.Top + mHeaderFrame.Height

    mFiltersVisible = False
End Sub
' =========================================================
' TOGGLE FILTERS
' =========================================================
Public Sub ToggleFilters()

    FiltersVisible = Not mFiltersVisible

End Sub
