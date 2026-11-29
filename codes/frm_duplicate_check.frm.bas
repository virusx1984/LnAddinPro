' UserForm: frm_duplicate_check
Option Explicit

' --- Event Handlers for Dynamic Controls ---
Public WithEvents btnAnalyze As MSForms.CommandButton
Public WithEvents btnHighlight As MSForms.CommandButton
Public WithEvents btnSelect As MSForms.CommandButton
Public WithEvents btnClose As MSForms.CommandButton

' --- Control References ---
Private refRange As Object          ' RefEdit or TextBox
Private lblBanner As MSForms.Label  ' Prominent Red/Green status block
Private lblDetail As MSForms.Label
Private frameAction As MSForms.Frame

' --- Data Variables ---
Private m_TargetRange As Range
Private m_DuplicateRanges As Range  ' Stores the result range (union of duplicates)
Private Const CELL_LIMIT As Long = 100000 ' Conservative Threshold

' ==============================================================================
' UI INITIALIZATION
' ==============================================================================
Private Sub UserForm_Initialize()
    Me.Caption = "Duplicate Check Wizard"
    Me.Width = 360
    Me.Height = 330

    Dim currentTop As Single: currentTop = 10
    Const MARGIN As Single = 10
    Const CTRL_W As Single = 320

    ' --- Section 1: Range Selection ---
    With Me.Controls.Add("Forms.Label.1", "lblRng")
        .Caption = "1. Select Data Range:"
        .Left = MARGIN: .Top = currentTop: .Width = CTRL_W
    End With
    currentTop = currentTop + 15

    ' Try to create RefEdit, fallback to TextBox
    On Error Resume Next
    Set refRange = Me.Controls.Add("RefEdit.Ctrl", "refRange")
    If Err.Number <> 0 Then Set refRange = Me.Controls.Add("Forms.TextBox.1", "refRange")
    On Error GoTo 0

    With refRange
        .Left = MARGIN: .Top = currentTop: .Width = CTRL_W: .Height = 18
        If TypeName(Selection) = "Range" Then
            If Selection.Cells.CountLarge <= CELL_LIMIT Then
                .Value = Selection.Address(External:=False)
            End If
        End If
    End With
    currentTop = currentTop + 35

    ' --- Section 2: Analysis ---
    Set btnAnalyze = Me.Controls.Add("Forms.CommandButton.1", "btnAnalyze")
    With btnAnalyze
        .Caption = "Analyze Cells"
        .Left = MARGIN: .Top = currentTop: .Width = 120: .Height = 28
        .Font.bold = True
    End With

    Set btnClose = Me.Controls.Add("Forms.CommandButton.1", "btnClose")
    With btnClose
        .Caption = "Close"
        .Left = Me.InsideWidth - 90: .Top = currentTop: .Width = 80: .Height = 28
    End With
    currentTop = currentTop + 40

    ' --- Section 3: Results & Actions (Hidden initially) ---
    Set frameAction = Me.Controls.Add("Forms.Frame.1", "frameAction")
    With frameAction
        .Caption = "Results & Actions"
        .Left = MARGIN: .Top = currentTop: .Width = CTRL_W: .Height = 120
        .Visible = False
    End With

    ' Prominent Red/Green Status Block inside Frame
    Set lblBanner = frameAction.Controls.Add("Forms.Label.1", "lblBanner")
    With lblBanner
        .Left = 10: .Top = 18: .Width = 300: .Height = 28
        .Font.Size = 11
        .Font.bold = True
        .TextAlign = fmTextAlignCenter
        .BorderStyle = fmBorderStyleSingle
    End With
    SetStatusBanner "NONE", 0

    Set lblDetail = frameAction.Controls.Add("Forms.Label.1", "lblDetail")
    With lblDetail
        .Caption = "Details..."
        .Left = 10: .Top = 52: .Width = 300: .ForeColor = &H555555
    End With

    ' Action Buttons inside Frame
    Set btnHighlight = frameAction.Controls.Add("Forms.CommandButton.1", "btnHighlight")
    With btnHighlight
        .Caption = "Highlight All"
        .Left = 10: .Top = 78: .Width = 90: .Height = 26
    End With

    Set btnSelect = frameAction.Controls.Add("Forms.CommandButton.1", "btnSelect")
    With btnSelect
        .Caption = "Select Cells"
        .Left = 110: .Top = 78: .Width = 90: .Height = 26
    End With

    ' Adjust form height based on final position
    Me.Height = currentTop + 160
End Sub

' ==============================================================================
' LOGIC: STATUS BANNER HELPER
' ==============================================================================
Private Sub SetStatusBanner(ByVal stateMode As String, ByVal dupCount As Long)
    Select Case UCase(stateMode)
        Case "DUP"
            ' Red block: Duplicates found
            lblBanner.Caption = "DUPLICATES FOUND (" & dupCount & ")"
            lblBanner.BackColor = RGB(255, 199, 206)
            lblBanner.ForeColor = RGB(156, 0, 6)
            lblBanner.BorderColor = RGB(220, 53, 69)
        Case "CLEAN"
            ' Green block: No duplicates found
            lblBanner.Caption = "NO DUPLICATES"
            lblBanner.BackColor = RGB(198, 239, 206)
            lblBanner.ForeColor = RGB(0, 97, 0)
            lblBanner.BorderColor = RGB(40, 167, 69)
        Case Else
            ' Neutral state before analysis
            lblBanner.Caption = "NOT ANALYZED"
            lblBanner.BackColor = RGB(238, 238, 238)
            lblBanner.ForeColor = RGB(80, 80, 80)
            lblBanner.BorderColor = RGB(180, 180, 180)
    End Select
End Sub

' ==============================================================================
' LOGIC: ANALYZE BUTTON (Single Cell Mode - Highlight ALL Duplicates)
' ==============================================================================
Private Sub btnAnalyze_Click()
    Dim r As Long, c As Long
    Dim cellVal As String
    Dim dict As Object
    Dim dataArr As Variant
    Dim dupCount As Long

    ' 1. Validate Range
    On Error Resume Next
    Set m_TargetRange = Range(refRange.Value)
    On Error GoTo 0

    If m_TargetRange Is Nothing Then
        MsgBox "Invalid range selected.", vbExclamation
        Exit Sub
    End If

    ' 2. SAFETY CHECK
    If m_TargetRange.Cells.CountLarge > CELL_LIMIT Then
        MsgBox "Safety Stop: Selection exceeds " & Format(CELL_LIMIT, "#,##0") & " cells.", vbCritical
        Exit Sub
    End If

    ' 3. Perform Analysis
    Set dict = CreateObject("Scripting.Dictionary")
    Set m_DuplicateRanges = Nothing
    dupCount = 0

    ' Read to array for speed
    ' Handle single cell selection edge case to prevent error
    If m_TargetRange.Cells.CountLarge = 1 Then
        ReDim dataArr(1 To 1, 1 To 1)
        dataArr(1, 1) = m_TargetRange.Value
    Else
        dataArr = m_TargetRange.Value
    End If

    ' --- STEP 1: Count Frequencies ---
    For r = 1 To UBound(dataArr, 1)
        For c = 1 To UBound(dataArr, 2)
            cellVal = Trim(CStr(dataArr(r, c)))

            If cellVal <> "" Then ' Skip empty cells
                If dict.Exists(cellVal) Then
                    dict(cellVal) = dict(cellVal) + 1
                Else
                    dict.Add cellVal, 1
                End If
            End If
        Next c
    Next r

    ' --- STEP 2: Collect ALL cells involved in duplication ---
    For r = 1 To UBound(dataArr, 1)
        For c = 1 To UBound(dataArr, 2)
            cellVal = Trim(CStr(dataArr(r, c)))

            If cellVal <> "" Then
                If dict.Exists(cellVal) Then
                    ' If the total count is > 1, this cell is part of a duplicate set
                    If dict(cellVal) > 1 Then
                        dupCount = dupCount + 1

                        If m_DuplicateRanges Is Nothing Then
                            Set m_DuplicateRanges = m_TargetRange.Cells(r, c)
                        Else
                            Set m_DuplicateRanges = Union(m_DuplicateRanges, m_TargetRange.Cells(r, c))
                        End If
                    End If
                End If
            End If
        Next c
    Next r

    ' 4. Update UI with prominent Red/Green block
    frameAction.Visible = True
    If dupCount > 0 Then
        SetStatusBanner "DUP", dupCount
        lblDetail.Caption = "Total cells involved: " & dupCount
        btnHighlight.Enabled = True
        btnSelect.Enabled = True
    Else
        SetStatusBanner "CLEAN", 0
        lblDetail.Caption = "All cells contain unique values."
        btnHighlight.Enabled = False
        btnSelect.Enabled = False
    End If

    ' Clean up
    Set dict = Nothing
End Sub

' ==============================================================================
' LOGIC: ACTION BUTTONS
' ==============================================================================
Private Sub btnHighlight_Click()
    If m_DuplicateRanges Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    ' Highlight duplicate cells with soft warning red
    m_DuplicateRanges.Interior.Color = RGB(255, 199, 206)
    Application.ScreenUpdating = True

    MsgBox "Duplicate cells highlighted.", vbInformation
    Unload Me
End Sub

Private Sub btnSelect_Click()
    If m_DuplicateRanges Is Nothing Then Exit Sub
    ' Select only the duplicate cells
    m_DuplicateRanges.Select
    MsgBox "Duplicate cells selected.", vbInformation
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub