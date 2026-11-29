Option Explicit

' ==============================================================================
' SUB: Manual_Register_LNF
' Purpose: A wrapper to safely register function descriptions.
'          It checks if Excel is ready (has visible windows) to avoid Error 1004.
'          It also saves the Add-in to persist changes.
' ==============================================================================
Public Sub Manual_Register_LNF()
    
    ' 1. Check if there are any visible workbooks open.
    '    Application.MacroOptions requires a visible window context to run safely.
    If Application.Windows.count = 0 Then
        MsgBox "Cannot register functions when no workbook is open." & vbCrLf & _
               "Please open or create a blank workbook and try again.", _
               vbExclamation, "Registration Skipped"
        Exit Sub
    End If
    
    ' 2. Error Handling to catch unexpected issues
    On Error GoTo ErrHandler
    
    ' 3. Call the main registration routine
    Call Register_LNF_Functions
    
    ' 4. Critical: Save the Add-in itself to persist the descriptions!
    '    If you don't save ThisWorkbook, the descriptions will be lost on restart.
    If ThisWorkbook.IsAddin Then
        ThisWorkbook.Save
    End If
    
    ' 5. Success Message
    MsgBox "LNF Functions registered and Add-in saved successfully!", _
           vbInformation, "Success"
    
    Exit Sub

ErrHandler:
    MsgBox "An error occurred during registration: " & Err.Description, _
           vbCritical, "Error " & Err.Number
End Sub

' ==============================================================================
' SUB: Register_LNF_Functions
' Purpose: Registers function descriptions and argument help text for the
'          Excel Function Wizard (Shift + F3).
' Usage:   Call this from Workbook_Open in ThisWorkbook.
' ==============================================================================
Public Sub Register_LNF_Functions()
    
    Dim categoryName As String
    categoryName = "LNF Tools" ' This category will appear in the Function Wizard
    
    ' --- 1. LNF_Join ---
    Application.MacroOptions _
        Macro:="LNF_Join", _
        Description:="Concatenates text from a range into a single string with optional delimiters and surrounding characters.", _
        category:=categoryName, _
        ArgumentDescriptions:=Array( _
            "sourceRange: The range of cells to join.", _
            "joinString: The delimiter string (e.g., comma).", _
            "leftSurround: (Optional) Character(s) to add before each item.", _
            "rightSurround: (Optional) Character(s) to add after each item. Defaults to leftSurround if omitted." _
        )

    ' --- 2. LNF_RegexExtract ---
    Application.MacroOptions _
        Macro:="LNF_RegexExtract", _
        Description:="Extracts the first substring matching a Regular Expression pattern.", _
        category:=categoryName, _
        ArgumentDescriptions:=Array( _
            "sourceText: The original text to search.", _
            "pattern: The Regex pattern (e.g., ""\d+"" for numbers).", _
            "ignoreCase: (Optional) True to ignore case. Default is True." _
        )

    ' --- 3. LNF_ExtractNumber ---
    Application.MacroOptions _
        Macro:="LNF_ExtractNumber", _
        Description:="Removes non-numeric characters from a string, keeping only digits, decimal points, and leading negative signs.", _
        category:=categoryName, _
        ArgumentDescriptions:=Array( _
            "sourceText: The dirty string containing numbers (e.g., ""USD 1,200.00"")." _
        )

    ' --- 4. LNF_GetLastRow ---
    Application.MacroOptions _
        Macro:="LNF_GetLastRow", _
        Description:="Returns the row number of the last non-empty cell in a specific column.", _
        category:=categoryName, _
        ArgumentDescriptions:=Array( _
            "ws: The target Worksheet object.", _
            "col: (Optional) The column index (1) or letter (""A""). Default is 1." _
        )
        
    ' --- 5. LNF_Exists ---
    Application.MacroOptions _
        Macro:="LNF_Exists", _
        Description:="Checks if a specific value exists within a Range or an Array.", _
        category:=categoryName, _
        ArgumentDescriptions:=Array( _
            "valueToFind: The value to search for.", _
            "sourceContainer: The search scope (Range object or Array)." _
        )

    ' --- 6. LNF_VLookupNth ---
    Application.MacroOptions _
        Macro:="LNF_VLookupNth", _
        Description:="Advanced VLookup that retrieves the N-th match instead of just the first one.", _
        category:=categoryName, _
        ArgumentDescriptions:=Array( _
            "lookupVal: The value to look up.", _
            "searchRng: The range to search within (e.g., Column A).", _
            "returnColOffset: The number of columns to the right to retrieve data from (0 = same column).", _
            "matchIndex: Which match instance to return (1 = first, 2 = second, etc.)." _
        )
        
    ' --- 7. LNF_FT_AllocFormula ---
    Application.MacroOptions _
        Macro:="LNF_FT_AllocFormula", _
        Description:="Generates the formula text for the current cell. Deduction accepts multiple arguments like SUM.", _
        category:=categoryName, _
        ArgumentDescriptions:=Array( _
            "anchorCell: The cell immediately left of the result area.", _
            "dataCell: The first cell of the data row.", _
            "deductCells: The cells to deduct." _
        )
        
    
    ' --- 8. LNF_FT_SPN ---
    Application.MacroOptions _
        Macro:="LNF_FT_SPN", _
        Description:="Generates a short part number (SPN) formula: 11 chars for OLD format, 8 chars for NEW format.", _
        category:=categoryName, _
        ArgumentDescriptions:=Array( _
            "tgCell: The cell holding the full part number.", _
            "rowAbs: (Optional) True to freeze the row. Default is False.", _
            "colAbs: (Optional) True to freeze the column. Default is False." _
        )

    ' --- 9. LNF_FT_SPN2 ---
    Application.MacroOptions _
        Macro:="LNF_FT_SPN2", _
        Description:="Generates a short part number (SPN2) formula: 12 chars for OLD format, 9 chars for NEW format.", _
        category:=categoryName, _
        ArgumentDescriptions:=Array( _
            "tgCell: The cell holding the full part number.", _
            "rowAbs: (Optional) True to freeze the row. Default is False.", _
            "colAbs: (Optional) True to freeze the column. Default is False." _
        )

    ' --- 10. LNF_FT_SPN3 ---
    Application.MacroOptions _
        Macro:="LNF_FT_SPN3", _
        Description:="Generates a short part number (SPN3) formula: 13 chars for OLD format, 11 chars for NEW format.", _
        category:=categoryName, _
        ArgumentDescriptions:=Array( _
            "tgCell: The cell holding the full part number.", _
            "rowAbs: (Optional) True to freeze the row. Default is False.", _
            "colAbs: (Optional) True to freeze the column. Default is False." _
        )

    ' --- 11. LNF_FT_VER3 ---
    Application.MacroOptions _
        Macro:="LNF_FT_VER3", _
        Description:="Generates a version suffix (VER3) formula: last 2 chars for OLD format, last 4 chars for NEW format.", _
        category:=categoryName, _
        ArgumentDescriptions:=Array( _
            "tgCell: The cell holding the full part number.", _
            "rowAbs: (Optional) True to freeze the row. Default is False.", _
            "colAbs: (Optional) True to freeze the column. Default is False." _
        )

    
    ' Optional: Confirmation message for debugging (comment out in production)
    ' MsgBox "LNF Function descriptions registered successfully.", vbInformation
    
End Sub

' ==============================================================================
' FUNCTION: LNF_Join
' Purpose:  Concatenates text from a given range of cells.
' ==============================================================================
Public Function LNF_Join(ByVal sourceRange As Range, ByVal joinString As String, _
                         Optional ByVal leftSurround As String = "", _
                         Optional ByVal rightSurround As String = "") As String
    
    Dim cell As Range
    Dim resultString As String
    
    ' If the right surround string is not provided, use the left surround string.
    If rightSurround = "" Then rightSurround = leftSurround
    
    ' Loop through each cell in the provided range.
    For Each cell In sourceRange
        ' Avoid processing empty cells unless specifically desired.
        ' This prevents extra delimiters in the final string.
        If Not IsEmpty(cell.Value) And Len(CStr(cell.Value)) > 0 Then
            ' Append the join string if the result string is not empty.
            If Len(resultString) > 0 Then
                resultString = resultString & joinString
            End If
            
            ' Append the surrounding characters and the cell's text.
            resultString = resultString & leftSurround & CStr(cell.Value) & rightSurround
        End If
    Next cell
    
    LNF_Join = resultString
    
End Function

' ==============================================================================
' FUNCTION: LNF_RegexExtract
' Purpose:  Extracts a substring using Regular Expressions.
' Note:     Uses Late Binding (CreateObject) to avoid reference issues.
' ==============================================================================
Public Function LNF_RegexExtract(ByVal sourceText As String, ByVal pattern As String, _
                                 Optional ByVal ignoreCase As Boolean = True) As String
    Dim regEx As Object
    Dim matches As Object
    
    On Error Resume Next
    Set regEx = CreateObject("VBScript.RegExp")
    
    With regEx
        .Global = False      ' Return only the first match
        .MultiLine = False
        .ignoreCase = ignoreCase
        .pattern = pattern
    End With
    
    If regEx.Test(sourceText) Then
        Set matches = regEx.Execute(sourceText)
        LNF_RegexExtract = matches(0).Value
    Else
        LNF_RegexExtract = ""
    End If
    On Error GoTo 0
End Function

' ==============================================================================
' FUNCTION: LNF_ExtractNumber
' Purpose:  Cleans a string to return only numeric values.
'           Handles decimal points and leading negative signs.
' ==============================================================================
Public Function LNF_ExtractNumber(ByVal sourceText As String) As Double
    Dim i As Integer
    Dim strResult As String
    Dim char As String
    Dim hasDecimal As Boolean
    
    strResult = ""
    hasDecimal = False
    
    For i = 1 To Len(sourceText)
        char = Mid(sourceText, i, 1)
        
        ' Allow digits
        If IsNumeric(char) Then
            strResult = strResult & char
        
        ' Allow one decimal point
        ElseIf char = "." And Not hasDecimal Then
            strResult = strResult & char
            hasDecimal = True
            
        ' Allow negative sign only at the very beginning
        ElseIf char = "-" And Len(strResult) = 0 Then
            strResult = strResult & char
        End If
    Next i
    
    If Len(strResult) > 0 Then
        LNF_ExtractNumber = Val(strResult)
    Else
        LNF_ExtractNumber = 0
    End If
End Function

' ==============================================================================
' FUNCTION: LNF_GetLastRow
' Purpose:  Finds the last used row in a specific column.
'           More reliable than UsedRange.
' ==============================================================================
Public Function LNF_GetLastRow(ByVal ws As Worksheet, Optional ByVal col As Variant = 1) As Long
    On Error Resume Next
    ' Equivalent to Ctrl+Up from the bottom of the sheet
    LNF_GetLastRow = ws.Cells(ws.Rows.count, col).End(xlUp).Row
    On Error GoTo 0
End Function

' ==============================================================================
' FUNCTION: LNF_Exists
' Purpose:  Checks if a value exists in a Range or Array.
' ==============================================================================
Public Function LNF_Exists(ByVal valueToFind As Variant, ByVal sourceContainer As Variant) As Boolean
    Dim item As Variant
    
    LNF_Exists = False
    
    ' Case 1: Container is a Range object
    If TypeName(sourceContainer) = "Range" Then
        Dim rng As Range
        ' LookAt:=xlWhole ensures exact match
        Set rng = sourceContainer.Find(What:=valueToFind, LookIn:=xlValues, _
                                       LookAt:=xlWhole, MatchCase:=False)
        If Not rng Is Nothing Then LNF_Exists = True
        
    ' Case 2: Container is an Array
    ElseIf IsArray(sourceContainer) Then
        For Each item In sourceContainer
            If CStr(item) = CStr(valueToFind) Then
                LNF_Exists = True
                Exit Function
            End If
        Next item
    End If
End Function

' ==============================================================================
' FUNCTION: LNF_VLookupNth
' Purpose:  Performs a lookup but retrieves the N-th match.
' ==============================================================================
Public Function LNF_VLookupNth(ByVal lookupVal As Variant, ByVal searchRng As Range, _
                               ByVal returnColOffset As Integer, ByVal matchIndex As Integer) As Variant
    Dim cell As Range
    Dim count As Integer
    
    count = 0
    LNF_VLookupNth = Empty ' Return empty if not found
    
    For Each cell In searchRng
        If cell.Value = lookupVal Then
            count = count + 1
            If count = matchIndex Then
                LNF_VLookupNth = cell.offset(0, returnColOffset).Value
                Exit Function
            End If
        End If
    Next cell
End Function

' ==============================================================================
' UDF: LNF_FT_AllocFormula
' Purpose: Generate the formula text for the CURRENT cell.
'
' IMPORTANT:
'   anchorCell defines where the RESULT area starts (result start column =
'   anchorCell.Column + 1). It is used for the COLUMN() check and validation.
'   dataCell defines the DATA row and the START COLUMN of the cumulative
'   supply/demand range. The cumulative range therefore runs from
'   dataCell's column to the caller's column, along dataCell's row.
'
' CROSS-SHEET SAFETY:
'   - All data-sheet references are fully qualified with the data sheet name.
'   - Deduction addresses are generated with External:=True.
'   - The cumulative range starts at dataCell's column (dCol), not at the
'     result-area start column (sCol).
'   - The result row (previous columns) lives on the caller's sheet.
'
' Usage (enter in G48, drag right):
'   =LNF_FT_AllocFormula($F$48, $G$45, $F$45)                    ' one deduction
'   =LNF_FT_AllocFormula($F$48, $G$45, $F$45, $F$47, $G$50)      ' many deductions
'   =LNF_FT_AllocFormula($F$48, $G$45, $F$45:$G$45, $J$50)       ' mixed range + cell
'   =LNF_FT_AllocFormula($F$48, $G$45, $F:$F)                    ' whole column
'
' @param anchorCell   Cell immediately to the LEFT of the result area.
' @param dataCell     First cell of the data row (defines data row + start col).
' @param deductCells  One or more deduction cells / ranges / constants.
' @return             Formula text (no leading "="), or "#ERR: ..." string.
' ==============================================================================
Public Function LNF_FT_AllocFormula( _
    ByVal anchorCell As Range, _
    ByVal dataCell As Range, _
    ParamArray deductCells() As Variant _
) As String

    Dim caller As Range, rng As Range, area As Range
    Dim tCol As String, sCol As String, dCol As String, prevCol As String
    Dim tIdx As Long, sIdx As Long, dIdx As Long
    Dim dataRow As Long, resultRow As Long
    Dim deductExpr As String, cumSum As String
    Dim i As Long, j As Long
    Dim addrList As String
    Dim count As Long

    Dim callerSheet As String
    Dim dataSheet As String

    ' --- Get the calling cell (address only; no circular reference) ---
    On Error Resume Next
    Set caller = Application.caller
    On Error GoTo 0
    If caller Is Nothing Then
        LNF_FT_AllocFormula = "#ERR: no caller"
        Exit Function
    End If

    ' --- Sheet names, quoted for use in formula text ---
    callerSheet = "'" & caller.Worksheet.Name & "'!"
    dataSheet = "'" & dataCell.Worksheet.Name & "'!"

    ' --- Geometry ---
    '     tCol / tIdx / resultRow : caller (result cell)
    '     sCol / sIdx             : result-area start column (anchor + 1)
    '     dCol / dIdx / dataRow   : data start column + data row
    tCol = Split(caller.Address(True, False), "$")(0)
    tIdx = caller.Column
    resultRow = caller.Row

    sIdx = anchorCell.Column + 1
    sCol = Split(anchorCell.Worksheet.Cells(1, sIdx).Address(True, False), "$")(0)

    dIdx = dataCell.Column
    dCol = Split(dataCell.Worksheet.Cells(1, dIdx).Address(True, False), "$")(0)
    dataRow = dataCell.Row

    ' --- Validation ---
    If sIdx < 1 Then
        LNF_FT_AllocFormula = "#ERR: invalid anchorCell"
        Exit Function
    End If
    If tIdx < sIdx Then
        LNF_FT_AllocFormula = "#ERR: caller is left of the derived start column"
        Exit Function
    End If
    If UBound(deductCells) < LBound(deductCells) Then
        LNF_FT_AllocFormula = "#ERR: at least one deduction cell is required"
        Exit Function
    End If

    ' --- Build deduction expression from all ParamArray items (inlined) ---
    '     External:=True ensures cross-sheet references are written as
    '     'SheetName'!$A$1 instead of a bare $A$1.
    addrList = ""
    count = 0
    For i = LBound(deductCells) To UBound(deductCells)
        If IsObject(deductCells(i)) Then
            Set rng = deductCells(i)
            For j = 1 To rng.Areas.count
                Set area = rng.Areas(j)
                If Len(addrList) > 0 Then addrList = addrList & ","
                addrList = addrList & area.Address(False, True, xlA1, True)
                count = count + 1
            Next j
        Else
            If Len(addrList) > 0 Then addrList = addrList & ","
            addrList = addrList & CStr(deductCells(i))
            count = count + 1
        End If
    Next i

    If count = 1 Then
        deductExpr = addrList
    Else
        deductExpr = "SUM(" & addrList & ")"
    End If

    ' --- Cumulative supply / demand: runs along the DATA row on the DATA sheet,
    '     starting at dataCell's column (dCol) and ending at the caller's column
    '     (tCol). Both endpoints are data-sheet qualified.
    cumSum = "SUM(" & dataSheet & "$" & dCol & dataRow & ":" & _
             dataSheet & dCol & dataRow & ")"

    ' --- Previous column letter: result row lives on the caller's sheet ---
    prevCol = Split(caller.Worksheet.Cells(1, tIdx - 1).Address(True, False), "$")(0)

    ' --- Assemble ---
    '     COLUMN() checks:
    '       left  = caller's current column
    '       right = result-area start column (sCol, from anchorCell)
    LNF_FT_AllocFormula = "=MAX(0,IF(COLUMN(" & callerSheet & tCol & resultRow & ")=" & _
                          "COLUMN(" & callerSheet & "$" & sCol & "$" & resultRow & ")," & _
                          cumSum & "-" & deductExpr & "," & _
                          cumSum & "-SUM(" & callerSheet & prevCol & resultRow & ":" & _
                          callerSheet & "$" & sCol & resultRow & ")-" & deductExpr & "))"

End Function

' ==============================================================================
' UDF: LNF_FT_SPN
' Purpose: Generate the formula text for a SHORT PART NUMBER (SPN).
'
' Logic:
'   - Inspect characters 2, 3 and 4 of the target cell.
'   - If ALL THREE are digits -> OLD part-number format -> LEFT(tg, 11).
'   - Otherwise               -> NEW format             -> LEFT(tg, 8).
'
' Address control:
'   - The sheet name is ALWAYS included (External:=True).
'   - rowAbs / colAbs decide whether the row and/or column are frozen ($).
'     Defaults are FALSE (relative):
'       rowAbs = False, colAbs = False  -> 'Sheet'!G56
'       rowAbs = True,  colAbs = False  -> 'Sheet'!G$56
'       rowAbs = False, colAbs = True   -> 'Sheet'!$G56
'       rowAbs = True,  colAbs = True   -> 'Sheet'!$G$56
'
' Note:
'   - Returns FORMULA TEXT starting with "=".
'   - COUNT(--MID(...,{2,3,4},1)) = 3 means chars 2,3,4 are all digits.
'     Empty / short strings produce #VALUE! and are NOT counted, so they
'     fall to the 8-character branch.
'
' @param tgCell  The cell holding the full part number.
' @param rowAbs  Freeze the row?    (default False)
' @param colAbs  Freeze the column? (default False)
' @return        Formula text, e.g.
'                =IF(COUNT(--MID('Data'!G56,{2,3,4},1))=3,LEFT('Data'!G56,11),LEFT('Data'!G56,8))
' ==============================================================================
Public Function LNF_FT_SPN( _
    ByRef tgCell As Range, _
    Optional ByVal rowAbs As Boolean = False, _
    Optional ByVal colAbs As Boolean = False _
) As String

    Dim addr As String

    ' Build the address with the requested row/column freezing.
    ' External:=True always includes the sheet name ('SheetName'!G56).
    addr = tgCell.Address(RowAbsolute:=rowAbs, _
                          ColumnAbsolute:=colAbs, _
                          ReferenceStyle:=xlA1, _
                          External:=True)

    ' SPN formula:
    '   chars 2,3,4 all digits -> OLD format -> first 11 chars
    '   otherwise               -> NEW format -> first 8 chars
    LNF_FT_SPN = "=IF(COUNT(--MID(" & addr & ",{2,3,4},1))=3," & _
                 "LEFT(" & addr & ",11)," & _
                 "LEFT(" & addr & ",8))"

End Function


' ==============================================================================
' Shared format test:
'   characters 2,3,4 of tgCell are ALL digits  -> OLD part-number format
'   otherwise                                   -> NEW part-number format
'
' Counts used by each function:
'   SPN   : OLD = 11 , NEW = 8     (already defined above)
'   SPN2  : OLD = 12 , NEW = 9
'   SPN3  : OLD = 13 , NEW = 11
'   VER3  : OLD = right 2 chars , NEW = right 4 chars
'
' All functions:
'   - always include the sheet name (External:=True)
'   - rowAbs / colAbs default to FALSE (relative)
'   - return FORMULA TEXT starting with "="
' ==============================================================================


' ==============================================================================
' UDF: LNF_FT_SPN2
' Purpose: Short part number, variant 2.
'   OLD format (chars 2,3,4 all digits) -> first 12 characters.
'   NEW format                          -> first  9 characters.
'
' @param tgCell  The cell holding the full part number.
' @param rowAbs  Freeze the row?    (default False)
' @param colAbs  Freeze the column? (default False)
' @return        Formula text, e.g.
'                =IF(COUNT(--MID('Data'!G56,{2,3,4},1))=3,LEFT('Data'!G56,12),LEFT('Data'!G56,9))
' ==============================================================================
Public Function LNF_FT_SPN2( _
    ByRef tgCell As Range, _
    Optional ByVal rowAbs As Boolean = False, _
    Optional ByVal colAbs As Boolean = False _
) As String

    Dim addr As String

    addr = tgCell.Address(RowAbsolute:=rowAbs, _
                          ColumnAbsolute:=colAbs, _
                          ReferenceStyle:=xlA1, _
                          External:=True)

    LNF_FT_SPN2 = "=IF(COUNT(--MID(" & addr & ",{2,3,4},1))=3," & _
                  "LEFT(" & addr & ",12)," & _
                  "LEFT(" & addr & ",9))"

End Function


' ==============================================================================
' UDF: LNF_FT_SPN3
' Purpose: Short part number, variant 3.
'   OLD format (chars 2,3,4 all digits) -> first 13 characters.
'   NEW format                          -> first 11 characters.
'
' @param tgCell  The cell holding the full part number.
' @param rowAbs  Freeze the row?    (default False)
' @param colAbs  Freeze the column? (default False)
' @return        Formula text, e.g.
'                =IF(COUNT(--MID('Data'!G56,{2,3,4},1))=3,LEFT('Data'!G56,13),LEFT('Data'!G56,11))
' ==============================================================================
Public Function LNF_FT_SPN3( _
    ByRef tgCell As Range, _
    Optional ByVal rowAbs As Boolean = False, _
    Optional ByVal colAbs As Boolean = False _
) As String

    Dim addr As String

    addr = tgCell.Address(RowAbsolute:=rowAbs, _
                          ColumnAbsolute:=colAbs, _
                          ReferenceStyle:=xlA1, _
                          External:=True)

    LNF_FT_SPN3 = "=IF(COUNT(--MID(" & addr & ",{2,3,4},1))=3," & _
                  "LEFT(" & addr & ",13)," & _
                  "LEFT(" & addr & ",11))"

End Function


' ==============================================================================
' UDF: LNF_FT_VER3
' Purpose: Version suffix, variant 3.
'   OLD format (chars 2,3,4 all digits) -> RIGHT 2 characters.
'   NEW format                          -> RIGHT 4 characters.
'
' Note:
'   - Uses RIGHT() instead of LEFT() because this variant takes the
'     tail of the part number.
'   - Empty / short strings produce #VALUE! in the MID test and are
'     NOT counted, so they fall to the NEW (right 4) branch.
'
' @param tgCell  The cell holding the full part number.
' @param rowAbs  Freeze the row?    (default False)
' @param colAbs  Freeze the column? (default False)
' @return        Formula text, e.g.
'                =IF(COUNT(--MID('Data'!G56,{2,3,4},1))=3,RIGHT('Data'!G56,2),RIGHT('Data'!G56,4))
' ==============================================================================
Public Function LNF_FT_VER3( _
    ByRef tgCell As Range, _
    Optional ByVal rowAbs As Boolean = False, _
    Optional ByVal colAbs As Boolean = False _
) As String

    Dim addr As String

    addr = tgCell.Address(RowAbsolute:=rowAbs, _
                          ColumnAbsolute:=colAbs, _
                          ReferenceStyle:=xlA1, _
                          External:=True)

    LNF_FT_VER3 = "=IF(COUNT(--MID(" & addr & ",{2,3,4},1))=3," & _
                  "RIGHT(" & addr & ",2)," & _
                  "RIGHT(" & addr & ",4))"

End Function