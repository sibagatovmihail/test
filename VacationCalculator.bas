Attribute VB_Name = "VacationCalculator"
' ============================================================
' Module: VacationCalculator
' Purpose: Calculates the annual vacation entitlement for an
'          employee based on company policy rules.
'
' USAGE (Worksheet mode):
'   1. In your workbook, create a sheet named "Calculator"
'      (or rename Sheet1 to "Calculator").
'   2. Enter values in the following cells:
'        B2 → Age              (whole number, e.g. 35)
'        B3 → Disability %     (0–100, e.g. 0 or 60)
'        B4 → Years at Company (whole number, e.g. 5)
'   3. Run the macro RunVacationCalculator (assign it to a
'      button on the sheet, or press Alt+F8 and select it).
'   4. The result appears in cell B6.
'
' USAGE (InputBox mode):
'   If no sheet named "Calculator" is found, the macro will
'   prompt you for each value using pop-up input boxes.
'
' VACATION RULES:
'   Base entitlement .............. 20 days
'   Employee is under 18 .......... +4 days
'   Employee is older than 55 ..... +2 days
'   Disability level above 50% .... +5 days
'   Tenure longer than 10 years ... +3 days
' ============================================================
Option Explicit

' ─── Constants ───────────────────────────────────────────────
' Centralising every magic number here makes future policy
' changes a one-line edit instead of a codebase-wide search.

Private Const BASE_VACATION_DAYS  As Integer = 20  ' Default annual entitlement

Private Const YOUNG_AGE_THRESHOLD As Integer = 18  ' Employees strictly below this age
Private Const YOUNG_AGE_BONUS     As Integer = 4   ' Extra days for young workers

Private Const SENIOR_AGE_THRESHOLD As Integer = 55 ' Employees strictly above this age
Private Const SENIOR_AGE_BONUS     As Integer = 2  ' Extra days for senior workers

Private Const DISABILITY_THRESHOLD As Integer = 50 ' Disability % strictly above this
Private Const DISABILITY_BONUS     As Integer = 5  ' Extra days for disabled employees

Private Const TENURE_THRESHOLD    As Integer = 10  ' Years strictly above this threshold
Private Const TENURE_BONUS        As Integer = 3   ' Extra days for long-tenure employees

Private Const SHEET_NAME          As String = "Calculator" ' Expected worksheet name

' ─── Public API ──────────────────────────────────────────────

' CalculateVacationDays
' ---------------------
' Pure calculation function: given the three employee attributes,
' returns the total number of annual vacation days.
'
' Parameters:
'   age           – Employee's age in whole years (must be >= 0)
'   disabilityPct – Disability level as a percentage (0–100)
'   yearsAtCompany – Completed years of service (must be >= 0)
'
' Returns:
'   Total vacation days as an Integer
'
' Raises:
'   A run-time error (via Err.Raise) for any invalid input so
'   the caller can trap it and show a user-friendly message.
Public Function CalculateVacationDays( _
        ByVal age As Integer, _
        ByVal disabilityPct As Integer, _
        ByVal yearsAtCompany As Integer) As Integer

    ' ── Input validation ──────────────────────────────────────
    If age < 0 Then
        Err.Raise vbObjectError + 1, "CalculateVacationDays", _
            "Age cannot be negative (received: " & age & ")."
    End If

    If disabilityPct < 0 Or disabilityPct > 100 Then
        Err.Raise vbObjectError + 2, "CalculateVacationDays", _
            "Disability percentage must be between 0 and 100 " & _
            "(received: " & disabilityPct & ")."
    End If

    If yearsAtCompany < 0 Then
        Err.Raise vbObjectError + 3, "CalculateVacationDays", _
            "Years at company cannot be negative (received: " & yearsAtCompany & ")."
    End If

    ' ── Base entitlement ──────────────────────────────────────
    Dim totalDays As Integer
    totalDays = BASE_VACATION_DAYS

    ' ── Rule 1 – Young worker bonus ───────────────────────────
    ' Employees under 18 receive 4 extra days to comply with
    ' labour regulations protecting young workers.
    If age < YOUNG_AGE_THRESHOLD Then
        totalDays = totalDays + YOUNG_AGE_BONUS
    End If

    ' ── Rule 2 – Senior worker bonus ─────────────────────────
    ' Employees older than 55 receive 2 extra days in recognition
    ' of their experience and to support work-life balance.
    If age > SENIOR_AGE_THRESHOLD Then
        totalDays = totalDays + SENIOR_AGE_BONUS
    End If

    ' ── Rule 3 – Disability bonus ─────────────────────────────
    ' Employees with a disability level above 50% receive 5 extra
    ' days as a reasonable accommodation measure.
    If disabilityPct > DISABILITY_THRESHOLD Then
        totalDays = totalDays + DISABILITY_BONUS
    End If

    ' ── Rule 4 – Long-tenure bonus ────────────────────────────
    ' Employees who have worked at the company for more than
    ' 10 years receive 3 extra days as a loyalty reward.
    If yearsAtCompany > TENURE_THRESHOLD Then
        totalDays = totalDays + TENURE_BONUS
    End If

    CalculateVacationDays = totalDays
End Function

' ─── Entry-point macro ───────────────────────────────────────

' RunVacationCalculator
' ----------------------
' Orchestrates the full workflow:
'   1. Reads inputs (from the "Calculator" sheet or InputBoxes).
'   2. Calls CalculateVacationDays to apply the business rules.
'   3. Writes the result to the sheet (cell B6) and shows a
'      summary message box with a breakdown of applied bonuses.
'
' Assign this macro to a command button on the worksheet so
' end-users can run the calculation with a single click.
Public Sub RunVacationCalculator()

    Dim age           As Integer
    Dim disabilityPct As Integer
    Dim yearsAtComp   As Integer
    Dim totalDays     As Integer

    ' ── Step 1: Collect inputs ────────────────────────────────
    On Error GoTo InputError

    Dim ws As Worksheet
    Dim useSheet As Boolean
    useSheet = SheetExists(SHEET_NAME)

    If useSheet Then
        ' Read directly from the named worksheet cells
        Set ws = ThisWorkbook.Worksheets(SHEET_NAME)
        age           = CInt(ws.Range("B2").Value)
        disabilityPct = CInt(ws.Range("B3").Value)
        yearsAtComp   = CInt(ws.Range("B4").Value)
    Else
        ' Fallback: prompt the user with input dialog boxes
        age           = CInt(InputBoxValue("Employee age (whole years):"))
        disabilityPct = CInt(InputBoxValue("Disability level (0–100 %):"))
        yearsAtComp   = CInt(InputBoxValue("Years at the company:"))
    End If

    ' ── Step 2: Calculate ─────────────────────────────────────
    On Error GoTo CalculationError
    totalDays = CalculateVacationDays(age, disabilityPct, yearsAtComp)

    ' ── Step 3: Output the result ─────────────────────────────
    On Error GoTo OutputError

    If useSheet Then
        ws.Range("B6").Value = totalDays
        ' Apply a simple highlight so the result stands out
        ws.Range("B6").Interior.Color = RGB(198, 239, 206)  ' light green
        ws.Range("B6").Font.Bold = True
    End If

    ' Build a human-readable breakdown for the message box
    Dim summary As String
    summary = BuildSummary(age, disabilityPct, yearsAtComp, totalDays)

    MsgBox summary, vbInformation, "Vacation Entitlement Result"
    Exit Sub

' ── Error handlers ────────────────────────────────────────────
InputError:
    MsgBox "Could not read the inputs." & vbCrLf & _
           "Please make sure all values in B2, B3 and B4 " & _
           "are whole numbers and try again." & vbCrLf & vbCrLf & _
           "Technical detail: " & Err.Description, _
           vbCritical, "Input Error"
    Exit Sub

CalculationError:
    MsgBox "The calculation failed due to invalid input." & vbCrLf & vbCrLf & _
           Err.Description, vbCritical, "Validation Error"
    Exit Sub

OutputError:
    MsgBox "The result could not be written to the sheet." & vbCrLf & vbCrLf & _
           "Technical detail: " & Err.Description, _
           vbCritical, "Output Error"
End Sub

' ─── Private helpers ─────────────────────────────────────────

' SheetExists
' -----------
' Returns True if a worksheet with the given name exists in
' the active workbook; False otherwise.
Private Function SheetExists(ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    SheetExists = Not (ws Is Nothing)
End Function

' InputBoxValue
' -------------
' Wraps Application.InputBox to retrieve a value from the user.
' Raises an error (and thus cancels the whole macro) if the
' user clicks Cancel or leaves the box empty.
Private Function InputBoxValue(ByVal prompt As String) As String
    Dim result As String
    result = Application.InputBox(prompt, "Vacation Calculator", , , , , , 2)
    ' InputBox returns "" when the user cancels
    If result = "" Then
        Err.Raise vbObjectError + 99, "InputBoxValue", "User cancelled the input."
    End If
    InputBoxValue = result
End Function

' BuildSummary
' ------------
' Constructs a multi-line breakdown string that explains exactly
' how the total vacation entitlement was reached.
Private Function BuildSummary( _
        ByVal age As Integer, _
        ByVal disabilityPct As Integer, _
        ByVal yearsAtComp As Integer, _
        ByVal totalDays As Integer) As String

    Dim lines As String
    lines = "===== Vacation Entitlement Breakdown =====" & vbCrLf & vbCrLf

    ' Employee profile
    lines = lines & "Employee profile:" & vbCrLf
    lines = lines & "  Age               : " & age & " years" & vbCrLf
    lines = lines & "  Disability level  : " & disabilityPct & " %" & vbCrLf
    lines = lines & "  Tenure            : " & yearsAtComp & " years" & vbCrLf
    lines = lines & vbCrLf

    ' Applied rules
    lines = lines & "Applied rules:" & vbCrLf
    lines = lines & "  Base entitlement  : " & BASE_VACATION_DAYS & " days" & vbCrLf

    If age < YOUNG_AGE_THRESHOLD Then
        lines = lines & "  Young worker (<18): +" & YOUNG_AGE_BONUS & " days" & vbCrLf
    End If

    If age > SENIOR_AGE_THRESHOLD Then
        lines = lines & "  Senior worker (>55): +" & SENIOR_AGE_BONUS & " days" & vbCrLf
    End If

    If disabilityPct > DISABILITY_THRESHOLD Then
        lines = lines & "  Disability (>50%): +" & DISABILITY_BONUS & " days" & vbCrLf
    End If

    If yearsAtComp > TENURE_THRESHOLD Then
        lines = lines & "  Long tenure (>10y): +" & TENURE_BONUS & " days" & vbCrLf
    End If

    lines = lines & vbCrLf
    lines = lines & "─────────────────────────────────────────" & vbCrLf
    lines = lines & "  TOTAL VACATION DAYS: " & totalDays & " days" & vbCrLf
    lines = lines & "═════════════════════════════════════════"

    BuildSummary = lines
End Function
