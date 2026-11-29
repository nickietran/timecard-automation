Attribute VB_Name = "TimecardAutomation"
' Timecard automation (Excel VBA version)
'
' Same workflow as timecard_automation.py:
'   1. Billing pivot: hours and billing amount per client
'   2. One Excel file per client (saved in a "clients" folder next to this workbook)
'   3. California meal-period (lunch) penalty check
'
' How to use:
'   Open sample_timecards.xlsx, press Alt+F11, File > Import File, choose this file,
'   then press Alt+F8 and run RunTimecardAutomation.
'   The input sheet must be named "Timecards" with the same columns as the CSV.

Option Explicit

' California meal-period rules (simplified; see README for limits)
Private Const MEAL_MIN_MINUTES As Double = 30
Private Const FIRST_MEAL_TRIGGER_HOURS As Double = 5
Private Const FIRST_MEAL_DEADLINE_HOURS As Double = 5
Private Const SECOND_MEAL_TRIGGER_HOURS As Double = 10

Private Const INPUT_SHEET As String = "Timecards"
Private Const SUMMARY_SHEET As String = "Billing Summary"
Private Const PENALTY_SHEET As String = "Meal Penalties"

' Column positions in the results array
Private Const R_ID As Long = 1
Private Const R_NAME As Long = 2
Private Const R_CLIENT As Long = 3
Private Const R_DATE As Long = 4
Private Const R_IN As Long = 5
Private Const R_MEAL_OUT As Long = 6
Private Const R_MEAL_IN As Long = 7
Private Const R_OUT As Long = 8
Private Const R_HOURS As Long = 9
Private Const R_MEAL_MIN As Long = 10
Private Const R_BILL_RATE As Long = 11
Private Const R_BILLING As Long = 12
Private Const R_REASONS As Long = 13
Private Const R_PENALTY As Long = 14
Private Const R_LAST As Long = 14

Public Sub RunTimecardAutomation()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim cols(1 To 10) As Long
    Dim headers As Variant
    Dim lastRow As Long, n As Long, i As Long, r As Long

    Set wb = ActiveWorkbook
    On Error Resume Next
    Set ws = wb.Worksheets(INPUT_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "Sheet '" & INPUT_SHEET & "' was not found.", vbExclamation
        Exit Sub
    End If
    If wb.Path = "" Then
        MsgBox "Please save this workbook first, so the client files have a folder to go in.", vbExclamation
        Exit Sub
    End If

    ' 1. Find the required columns by header name
    headers = Array("employee_id", "employee_name", "client", "work_date", "time_in", _
                  "meal_out", "meal_in", "time_out", "bill_rate", "pay_rate")
    For i = 0 To 9
        cols(i + 1) = FindColumn(ws, CStr(headers(i)))
        If cols(i + 1) = 0 Then
            MsgBox "Missing required column: " & headers(i), vbExclamation
            Exit Sub
        End If
    Next i

    lastRow = ws.Cells(ws.Rows.Count, cols(1)).End(xlUp).Row
    If lastRow < 2 Then
        MsgBox "No timecard rows found.", vbExclamation
        Exit Sub
    End If
    n = lastRow - 1

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    On Error GoTo Fail

    ' 2. Calculate hours, billing and meal-period problems for every shift
    Dim results() As Variant
    ReDim results(1 To n, 1 To R_LAST)

    Dim tIn As Double, tMealOut As Double, tMealIn As Double, tOut As Double
    Dim hasIn As Boolean, hasMealOut As Boolean, hasMealIn As Boolean, hasOut As Boolean
    Dim mealMin As Double, shiftMin As Double, minBeforeMeal As Double, hours As Double
    Dim billRate As Double, payRate As Double, reasons As String, penaltyCount As Long

    For i = 1 To n
        r = i + 1
        tIn = ParseTime(ws.Cells(r, cols(5)).Value, hasIn)
        tMealOut = ParseTime(ws.Cells(r, cols(6)).Value, hasMealOut)
        tMealIn = ParseTime(ws.Cells(r, cols(7)).Value, hasMealIn)
        tOut = ParseTime(ws.Cells(r, cols(8)).Value, hasOut)

        If Not (hasIn And hasOut) Then
            Err.Raise vbObjectError + 1, , "Row " & r & ": every row needs a time_in and a time_out."
        End If
        If hasMealOut <> hasMealIn Then
            Err.Raise vbObjectError + 2, , "Row " & r & ": meal_out and meal_in must both be filled or both be blank."
        End If

        ' A time earlier than the one before it means the shift crossed midnight
        If tOut < tIn Then tOut = tOut + 1
        mealMin = 0
        minBeforeMeal = 0
        If hasMealOut Then
            If tMealOut < tIn Then tMealOut = tMealOut + 1
            If tMealIn < tMealOut Then tMealIn = tMealIn + 1
            mealMin = Round((tMealIn - tMealOut) * 1440, 0)
            minBeforeMeal = Round((tMealOut - tIn) * 1440, 0)
        End If
        shiftMin = Round((tOut - tIn) * 1440, 0)
        hours = Round((shiftMin - mealMin) / 60, 2)

        billRate = CDbl(ws.Cells(r, cols(9)).Value)
        payRate = CDbl(ws.Cells(r, cols(10)).Value)
        reasons = MealPenaltyReasons(hours, mealMin, minBeforeMeal)

        results(i, R_ID) = ws.Cells(r, cols(1)).Value
        results(i, R_NAME) = ws.Cells(r, cols(2)).Value
        results(i, R_CLIENT) = Trim$(CStr(ws.Cells(r, cols(3)).Value))
        results(i, R_DATE) = ws.Cells(r, cols(4)).Text
        results(i, R_IN) = ws.Cells(r, cols(5)).Text
        results(i, R_MEAL_OUT) = ws.Cells(r, cols(6)).Text
        results(i, R_MEAL_IN) = ws.Cells(r, cols(7)).Text
        results(i, R_OUT) = ws.Cells(r, cols(8)).Text
        results(i, R_HOURS) = hours
        results(i, R_MEAL_MIN) = mealMin
        results(i, R_BILL_RATE) = billRate
        results(i, R_BILLING) = Round(hours * billRate, 2)
        results(i, R_REASONS) = reasons
        If reasons <> "" Then
            results(i, R_PENALTY) = Round(payRate, 2)   ' 1 hour at the regular rate
            penaltyCount = penaltyCount + 1
        Else
            results(i, R_PENALTY) = 0
        End If
    Next i

    ' 3. Billing pivot per client
    Dim clients() As String, cHours() As Double, cBilling() As Double, cShifts() As Long
    Dim workerKeys() As String, cWorkers() As Long
    Dim nClients As Long, nWorkers As Long, k As Long, wKey As String
    ReDim clients(1 To n): ReDim cHours(1 To n): ReDim cBilling(1 To n)
    ReDim cShifts(1 To n): ReDim cWorkers(1 To n): ReDim workerKeys(1 To n)

    For i = 1 To n
        k = IndexOf(clients, nClients, CStr(results(i, R_CLIENT)))
        If k = 0 Then
            nClients = nClients + 1
            k = nClients
            clients(k) = CStr(results(i, R_CLIENT))
        End If
        cHours(k) = cHours(k) + results(i, R_HOURS)
        cBilling(k) = cBilling(k) + results(i, R_BILLING)
        cShifts(k) = cShifts(k) + 1

        wKey = clients(k) & "|" & CStr(results(i, R_ID))
        If IndexOf(workerKeys, nWorkers, wKey) = 0 Then
            nWorkers = nWorkers + 1
            workerKeys(nWorkers) = wKey
            cWorkers(k) = cWorkers(k) + 1
        End If
    Next i

    Dim outWs As Worksheet, totalBilling As Double
    Set outWs = FreshSheet(wb, SUMMARY_SHEET)
    outWs.Range("A1:E1").Value = Array("client", "workers", "shifts", "total_hours", "billing_amount")
    For k = 1 To nClients
        outWs.Cells(k + 1, 1).Value = clients(k)
        outWs.Cells(k + 1, 2).Value = cWorkers(k)
        outWs.Cells(k + 1, 3).Value = cShifts(k)
        outWs.Cells(k + 1, 4).Value = Round(cHours(k), 2)
        outWs.Cells(k + 1, 5).Value = Round(cBilling(k), 2)
        totalBilling = totalBilling + cBilling(k)
    Next k
    outWs.Range("A1").CurrentRegion.Sort Key1:=outWs.Range("A2"), Order1:=xlAscending, Header:=xlYes
    FormatTable outWs

    ' 4. Meal-period cases to review
    Set outWs = FreshSheet(wb, PENALTY_SHEET)
    outWs.Range("A1:L1").Value = Array("employee_id", "employee_name", "client", "work_date", "time_in", _
        "meal_out", "meal_in", "time_out", "hours_worked", "meal_minutes", "reasons", "penalty_pay")
    r = 1
    For i = 1 To n
        If results(i, R_REASONS) <> "" Then
            r = r + 1
            outWs.Cells(r, 1).Resize(1, 8).NumberFormat = "@"
            outWs.Cells(r, 1).Value = results(i, R_ID)
            outWs.Cells(r, 2).Value = results(i, R_NAME)
            outWs.Cells(r, 3).Value = results(i, R_CLIENT)
            outWs.Cells(r, 4).Value = results(i, R_DATE)
            outWs.Cells(r, 5).Value = results(i, R_IN)
            outWs.Cells(r, 6).Value = results(i, R_MEAL_OUT)
            outWs.Cells(r, 7).Value = results(i, R_MEAL_IN)
            outWs.Cells(r, 8).Value = results(i, R_OUT)
            outWs.Cells(r, 9).Value = results(i, R_HOURS)
            outWs.Cells(r, 10).Value = results(i, R_MEAL_MIN)
            outWs.Cells(r, 11).Value = results(i, R_REASONS)
            outWs.Cells(r, 12).Value = results(i, R_PENALTY)
        End If
    Next i
    FormatTable outWs

    ' 5. One file per client
    Dim folder As String
    folder = wb.Path & Application.PathSeparator & "clients"
    If Dir(folder, vbDirectory) = "" Then MkDir folder
    For k = 1 To nClients
        WriteClientFile results, n, clients(k), folder & Application.PathSeparator & SafeFileName(clients(k)) & ".xlsx"
    Next k

    wb.Worksheets(SUMMARY_SHEET).Activate
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    MsgBox "Processed " & n & " shifts for " & nClients & " clients." & vbCrLf & _
           "Total billing: " & Format(totalBilling, "$#,##0.00") & vbCrLf & _
           "Meal-period cases to review: " & penaltyCount & vbCrLf & _
           "Client files saved to: " & folder, vbInformation
    Exit Sub

Fail:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "Stopped: " & Err.Description, vbExclamation
End Sub

' Returns the meal-period problems for one shift, separated by "; " (empty = compliant)
Private Function MealPenaltyReasons(hours As Double, mealMin As Double, minBeforeMeal As Double) As String
    Dim s As String
    If hours <= FIRST_MEAL_TRIGGER_HOURS Then Exit Function

    If mealMin = 0 Then
        s = AddReason(s, "No meal break recorded")
    Else
        If mealMin < MEAL_MIN_MINUTES Then
            s = AddReason(s, "Meal break shorter than " & MEAL_MIN_MINUTES & " minutes")
        End If
        If minBeforeMeal > FIRST_MEAL_DEADLINE_HOURS * 60 Then
            s = AddReason(s, "Meal break started after hour " & FIRST_MEAL_DEADLINE_HOURS)
        End If
    End If
    If hours > SECOND_MEAL_TRIGGER_HOURS Then
        s = AddReason(s, "Second meal break required (over " & SECOND_MEAL_TRIGGER_HOURS & " hours)")
    End If
    MealPenaltyReasons = s
End Function

Private Function AddReason(current As String, reason As String) As String
    If current = "" Then
        AddReason = reason
    Else
        AddReason = current & "; " & reason
    End If
End Function

' Writes one client's timecards and per-worker billing to its own workbook
Private Sub WriteClientFile(results As Variant, n As Long, client As String, path As String)
    Dim nb As Workbook, ts As Worksheet, bs As Worksheet
    Dim i As Long, r As Long, k As Long, nW As Long
    Dim wIds() As String, wNames() As String, wRates() As Double, wHours() As Double, wBilling() As Double

    Set nb = Workbooks.Add(xlWBATWorksheet)   ' one blank sheet
    Set ts = nb.Worksheets(1)
    ts.Name = "Timecards"
    ts.Range("A1:J1").Value = Array("employee_id", "employee_name", "work_date", "time_in", "meal_out", _
        "meal_in", "time_out", "hours_worked", "bill_rate", "billing_amount")

    ReDim wIds(1 To n): ReDim wNames(1 To n): ReDim wRates(1 To n)
    ReDim wHours(1 To n): ReDim wBilling(1 To n)

    r = 1
    For i = 1 To n
        If results(i, R_CLIENT) = client Then
            r = r + 1
            ts.Cells(r, 1).Resize(1, 7).NumberFormat = "@"
            ts.Cells(r, 1).Value = results(i, R_ID)
            ts.Cells(r, 2).Value = results(i, R_NAME)
            ts.Cells(r, 3).Value = results(i, R_DATE)
            ts.Cells(r, 4).Value = results(i, R_IN)
            ts.Cells(r, 5).Value = results(i, R_MEAL_OUT)
            ts.Cells(r, 6).Value = results(i, R_MEAL_IN)
            ts.Cells(r, 7).Value = results(i, R_OUT)
            ts.Cells(r, 8).Value = results(i, R_HOURS)
            ts.Cells(r, 9).Value = results(i, R_BILL_RATE)
            ts.Cells(r, 10).Value = results(i, R_BILLING)

            k = IndexOf(wIds, nW, CStr(results(i, R_ID)))
            If k = 0 Then
                nW = nW + 1
                k = nW
                wIds(k) = CStr(results(i, R_ID))
                wNames(k) = CStr(results(i, R_NAME))
                wRates(k) = results(i, R_BILL_RATE)
            End If
            wHours(k) = wHours(k) + results(i, R_HOURS)
            wBilling(k) = wBilling(k) + results(i, R_BILLING)
        End If
    Next i
    FormatTable ts

    Set bs = nb.Worksheets.Add(After:=ts)
    bs.Name = "Billing"
    bs.Range("A1:E1").Value = Array("employee_id", "employee_name", "bill_rate", "total_hours", "billing_amount")
    For k = 1 To nW
        bs.Cells(k + 1, 1).Value = wIds(k)
        bs.Cells(k + 1, 2).Value = wNames(k)
        bs.Cells(k + 1, 3).Value = wRates(k)
        bs.Cells(k + 1, 4).Value = Round(wHours(k), 2)
        bs.Cells(k + 1, 5).Value = Round(wBilling(k), 2)
    Next k
    FormatTable bs

    nb.SaveAs Filename:=path, FileFormat:=51   ' 51 = .xlsx
    nb.Close SaveChanges:=False
End Sub

' Turns a time cell (real Excel time or text like "08:00") into a fraction of a day
Private Function ParseTime(v As Variant, ByRef ok As Boolean) As Double
    ok = False
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then
        If Trim$(v) = "" Then Exit Function
        ParseTime = CDbl(TimeValue(Trim$(v)))
    ElseIf IsNumeric(v) Or IsDate(v) Then
        ParseTime = CDbl(v) - Int(CDbl(v))
    Else
        Exit Function
    End If
    ok = True
End Function

Private Function FindColumn(ws As Worksheet, header As String) As Long
    Dim c As Long
    c = 1
    Do While Trim$(CStr(ws.Cells(1, c).Value)) <> ""
        If LCase$(Trim$(CStr(ws.Cells(1, c).Value))) = header Then
            FindColumn = c
            Exit Function
        End If
        c = c + 1
    Loop
End Function

Private Function IndexOf(arr() As String, count As Long, key As String) As Long
    Dim i As Long
    For i = 1 To count
        If arr(i) = key Then
            IndexOf = i
            Exit Function
        End If
    Next i
End Function

Private Function FreshSheet(wb As Workbook, sheetName As String) As Worksheet
    Dim sh As Worksheet
    On Error Resume Next
    wb.Worksheets(sheetName).Delete
    On Error GoTo 0
    Set sh = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    sh.Name = sheetName
    Set FreshSheet = sh
End Function

Private Sub FormatTable(ws As Worksheet)
    ws.Rows(1).Font.Bold = True
    ws.UsedRange.Columns.AutoFit
End Sub

Private Function SafeFileName(name As String) As String
    Dim i As Long, ch As String, s As String
    For i = 1 To Len(name)
        ch = Mid$(name, i, 1)
        If ch Like "[A-Za-z0-9]" Then
            s = s & ch
        ElseIf Right$(s, 1) <> "_" Then
            s = s & "_"
        End If
    Next i
    Do While Left$(s, 1) = "_": s = Mid$(s, 2): Loop
    Do While Right$(s, 1) = "_": s = Left$(s, Len(s) - 1): Loop
    If s = "" Then s = "unknown_client"
    SafeFileName = s
End Function
