Attribute VB_Name = "Module3"

Option Explicit

' ============================================================
'  CLOUD SYNC  -  Fuel Station phone app  <->  this workbook
'  Macros to run:  AddSyncButtons, SendDayToCloud, SendAllDaysToCloud, GetDaysFromCloud,
'                  LockDay, UnlockDay, ToggleDayLock, NewSheet, ImportWhatsApp, StartNewMonth
' ============================================================

' ---- Settings: fill these two in ----
Private Const CLOUD_URL As String = ""
Private Const CLOUD_KEY As String = ""
' Same password you use in the lock macros (leave empty if none)
Private Const SHEET_PASSWORD As String = ""
Private Const SYNC_SHEET As String = "_SYNC"
' Input cells that become read-only when a day is locked
Private Const LOCK_CELLS As String = "M1,N1,C3:C6,C8:C11,D14:E14,J3:J4,L3:L4,J10,L10,D18:D19,C20:C28,F20:F28,N19:N25,J15:J16"

' ---------------------------------------------------------------
'  PUBLIC MACROS
' ---------------------------------------------------------------
Sub SendDayToCloud()
    If Not IsDaySheet(ActiveSheet) Then
        MsgBox "Open a day sheet first (a sheet named like 003-12-26).", vbExclamation
        Exit Sub
    End If
    SendSheets True
End Sub

Sub SendAllDaysToCloud()
    SendSheets False
End Sub

' ---------------------------------------------------------------
'  DAY LOCK
' ---------------------------------------------------------------
Sub ToggleDayLock()
    If IsLockedSheet(ActiveSheet) Then UnlockDay Else LockDay
End Sub

Sub LockDay()
    Dim ws As Worksheet, wasProt As Boolean
    Set ws = ActiveSheet
    If Not IsDaySheet(ws) Then
        MsgBox "Open a day sheet first (a sheet named like 003-12-26).", vbExclamation
        Exit Sub
    End If
    If IsLockedSheet(ws) Then
        MsgBox "This day is already locked.", vbInformation
        Exit Sub
    End If
    wasProt = ws.ProtectContents
    On Error Resume Next
    If wasProt Then ws.Unprotect SHEET_PASSWORD
    On Error GoTo 0
    If ws.ProtectContents Then
        MsgBox "Could not unprotect " & ws.name & ". The password may be different from the one in the code.", vbExclamation
        Exit Sub
    End If
    SetDayLock ws, wasProt
    Application.StatusBar = "Day " & ws.name & " is locked."
    SendSheets True
End Sub

Sub DeleteDay()
    Dim ws As Worksheet, nm As String, dstr As String, body As String, stamp As String
    Set ws = ActiveSheet
    If Not IsDaySheet(ws) Then
        MsgBox "Open a day sheet first (a sheet named like 003-12-26).", vbExclamation
        Exit Sub
    End If
    nm = ws.name
    If MsgBox("Delete " & nm & " everywhere (Excel, cloud and phone)?", vbYesNo + vbQuestion) = vbNo Then Exit Sub

    On Error GoTo Fail
    stamp = Trim$(Str$(ServerNow()))
    dstr = IsoDate(ws.Range("M1").Value) & LaneOfSheet(ws)
    body = "{""key"":""" & Esc(CLOUD_KEY) & """,""days"":[{""date"":""" & dstr & """,""deleted"":1,""unlock"":1,""updatedAt"":" & stamp & ",""source"":""excel""}]}"
    CheckOk HttpPost(CLOUD_URL, body)

    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True
    Application.StatusBar = "Deleted " & nm & "."
    Exit Sub
Fail:
    Application.DisplayAlerts = True
    MsgBox "Could not delete on the cloud: " & Err.Description & vbLf & vbLf & "The sheet was left in place.", vbExclamation
End Sub

Sub UnlockDay()
    Dim ws As Worksheet, w As Worksheet, later As Boolean, msg As String, wasProt As Boolean
    Set ws = ActiveSheet
    If Not IsDaySheet(ws) Then
        MsgBox "Open a day sheet first (a sheet named like 003-12-26).", vbExclamation
        Exit Sub
    End If
    If Not IsLockedSheet(ws) Then
        MsgBox "This day is not locked.", vbInformation
        Exit Sub
    End If
    For Each w In ThisWorkbook.Worksheets
        If IsDaySheet(w) Then
            If CLng(Left$(w.name, 3)) > CLng(Left$(ws.name, 3)) Then later = True
        End If
    Next w
    msg = "Unlock " & ws.name & "?"
    If later Then msg = msg & vbLf & vbLf & "Later days take their start readings and stock from this day, so any change here will carry into them."
    If MsgBox(msg, vbYesNo + vbQuestion) = vbNo Then Exit Sub
    On Error Resume Next
    ws.Unprotect SHEET_PASSWORD
    On Error GoTo 0
    If ws.ProtectContents Then
        MsgBox "Could not unprotect " & ws.name & ". The password may be different from the one in the code.", vbExclamation
        Exit Sub
    End If
    wasProt = ClearDayLock(ws)
    If wasProt Then ws.Protect SHEET_PASSWORD
    Application.StatusBar = "Day " & ws.name & " is unlocked."
    SendSheets True
End Sub

' Adds the "Send this day", "Send all days" and "Get days from cloud" buttons to every day sheet
Sub AddSyncButtons()
    Dim ws As Worksheet, n As Long, bad As String
    For Each ws In ThisWorkbook.Worksheets
        If IsDaySheet(ws) Then
            If AddButtonsTo(ws) Then
                n = n + 1
            Else
                bad = bad & ws.name & " "
            End If
        End If
    Next ws
    MsgBox "Buttons added to " & n & " day sheet(s)." & _
           IIf(Len(bad) > 0, vbLf & vbLf & "Could not add to: " & bad & vbLf & "(check the sheet password in the code)", ""), vbInformation
End Sub

Sub GetDaysFromCloud()
    Dim js As String, days As Collection, d As Object
    Dim order() As Long, i As Long, j As Long, t As Long
    Dim nNew As Long, nUpd As Long, notes As String, res As Long
    Dim startSheet As Worksheet

    On Error GoTo Fail
    Set startSheet = ActiveSheet
    js = HttpGet(CLOUD_URL & "?action=list&since=0&key=" & UrlEnc(CLOUD_KEY))
    CheckOk js
    Set days = ParseDays(js)
    If days.Count = 0 Then
        MsgBox "There are no days on the cloud yet.", vbInformation
        Exit Sub
    End If

    ReDim order(1 To days.Count)
    For i = 1 To days.Count: order(i) = i: Next i
    For i = 1 To days.Count - 1
        For j = i + 1 To days.Count
            If RefOf(days(order(j))) < RefOf(days(order(i))) Then
                t = order(i): order(i) = order(j): order(j) = t
            End If
        Next j
    Next i

    Application.ScreenUpdating = False
    For i = 1 To days.Count
        Set d = days(order(i))
        res = ApplyOne(d, notes)
        If res = 1 Then nNew = nNew + 1
        If res = 2 Then nUpd = nUpd + 1
    Next i
    startSheet.Activate
    Application.ScreenUpdating = True

    MsgBox "Done." & vbLf & "New day sheets: " & nNew & vbLf & "Updated day sheets: " & nUpd & _
           IIf(Len(notes) > 0, vbLf & vbLf & notes, ""), vbInformation
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    MsgBox "Could not get days from the cloud." & vbLf & vbLf & Err.Description, vbExclamation
End Sub

' ---------------------------------------------------------------
'  SENDING
' ---------------------------------------------------------------
Private Sub SendSheets(ByVal onlyActive As Boolean)
    Dim ws As Worksheet, body As String, js As String, stamp As String
    Dim n As Long, saved As Collection, conf As Collection, v As Variant
    Dim skipped As String, msg As String, refused As Collection, sw As Worksheet, lockedMsg As String

    On Error GoTo Fail
    Application.Calculate
    stamp = Trim$(Str$(ServerNow()))

    For Each ws In ThisWorkbook.Worksheets
        If IsDaySheet(ws) Then
            If (Not onlyActive) Or (ws.name = ActiveSheet.name) Then
                If IsDate(ws.Range("M1").Value) And NumOK(ws.Range("N1").Value) Then
                    If n > 0 Then body = body & ","
                    body = body & DayJson(ws, stamp)
                    n = n + 1
                Else
                    skipped = skipped & ws.name & " "
                End If
            End If
        End If
    Next ws

    If n = 0 Then
        MsgBox "No day sheet with a date (M1) and driveway ref (N1) was found.", vbExclamation
        Exit Sub
    End If

    js = HttpPost(CLOUD_URL, "{""key"":""" & Esc(CLOUD_KEY) & """,""days"":[" & body & "]}")
    CheckOk js
    Set saved = ParseStrArray(js, "saved")
    Set conf = ParseStrArray(js, "conflicts")
    Set refused = ParseStrArray(js, "locked")

    For Each v In saved
        Set sw = SheetByDate(CStr(v))
        If Not sw Is Nothing Then SetSync CStr(v), Val(stamp), DaySig(sw), IsLockedSheet(sw)
    Next v
    For Each v In refused
        Set sw = SheetByDate(CStr(v))
        If Not sw Is Nothing Then
            If Not IsLockedSheet(sw) Then lockedMsg = lockedMsg & CStr(v) & "  "
        End If
    Next v

    msg = "Sent " & saved.Count & " day(s) to the cloud."
    If conf.Count > 0 Then
        msg = msg & vbLf & vbLf & conf.Count & " day(s) were NOT sent because the cloud copy is newer:" & vbLf
        For Each v In conf: msg = msg & CStr(v) & "  ": Next v
        msg = msg & vbLf & "Run Get days from cloud first."
    End If
    If Len(lockedMsg) > 0 Then msg = msg & vbLf & vbLf & "NOT changed, these days are locked on the cloud: " & lockedMsg & vbLf & "Unlock them first (on the phone or in Excel)."
    If Len(skipped) > 0 Then msg = msg & vbLf & vbLf & "Skipped (no date or ref): " & skipped
    MsgBox msg, vbInformation
    Exit Sub
Fail:
    MsgBox "Could not send to the cloud." & vbLf & vbLf & Err.Description, vbExclamation
End Sub

Private Function DayJson(ByVal ws As Worksheet, ByVal stamp As String, Optional ByVal forSig As Boolean = False) As String
    Dim s As String, i As Long, r As Long, k As Variant, a As Variant
    Dim keys As Variant, addrs As Variant, nm As String, v As Variant, lane As String

    lane = LaneOfSheet(ws)
    s = "{""date"":""" & IsoDate(ws.Range("M1").Value) & lane & """,""updatedAt"":" & stamp & ",""source"":""excel"""
    If lane <> "" Then s = s & ",""lane"":""" & lane & """"
    s = s & JNum("ref", ws.Range("N1").Value)

    keys = Array("bA", "bB", "dA", "dB", "pb", "pd", "rb", "rd", "dipB", "dipD", "tb", "td")
    addrs = Array("C3", "C5", "C8", "C10", "D14", "E14", "J4", "L4", "J10", "L10", "D18", "D19")
    For i = 0 To UBound(keys)
        s = s & JNum(CStr(keys(i)), ws.Range(CStr(addrs(i))).Value)
    Next i

    ' starts and opening stock are only sent when they are typed values (not carried by formula)
    keys = Array("sbA", "sbB", "sdA", "sdB", "openB", "openD")
    addrs = Array("C4", "C6", "C9", "C11", "J3", "L3")
    For i = 0 To UBound(keys)
        If Not ws.Range(CStr(addrs(i))).HasFormula Then
            s = s & JNum(CStr(keys(i)), ws.Range(CStr(addrs(i))).Value)
        End If
    Next i

    For r = 19 To 25
        If NumOK(ws.Cells(r, "M").Value) Then
            s = s & JNum("cc" & CLng(ws.Cells(r, "M").Value), ws.Cells(r, "N").Value)
        End If
    Next r

    For i = 1 To 9
        r = 19 + i
        nm = ""
        v = ws.Cells(r, "C").Value
        If Not IsError(v) Then nm = Trim$(CStr(v))
        If Len(nm) > 0 Then s = s & ",""dd" & i & "n"":""" & Esc(nm) & """"
        s = s & JNum("dd" & i & "a", ws.Cells(r, "F").Value)
    Next i

    If IsLockedSheet(ws) Then
        s = s & ",""locked"":1"
    ElseIf (Not forSig) And SyncWasLocked(IsoDate(ws.Range("M1").Value) & lane) Then
        s = s & ",""unlock"":1"
    End If

    DayJson = s & "}"
End Function

Private Function DaySig(ByVal ws As Worksheet) As String
    DaySig = DayJson(ws, "0", True)
End Function

Private Function JNum(ByVal key As String, ByVal v As Variant) As String
    If NumOK(v) Then JNum = ",""" & key & """:" & Trim$(Str$(CDbl(v)))
End Function

' ---------------------------------------------------------------
'  RECEIVING
' ---------------------------------------------------------------
' returns 0 = skipped, 1 = new sheet, 2 = updated sheet
Private Function ApplyOne(ByVal d As Object, ByRef notes As String) As Long
    Dim dstr As String, baseD As String, dt As Date, ref As Long, dayNum As Long, lane As String, nm As String, ws As Worksheet
    Dim stamp As Double, st0 As Double, sig0 As String, hasRec As Boolean, isNew As Boolean
    Dim tpl As Worksheet, prev As Worksheet, last As Worksheet, hard As Boolean, firstWs As Worksheet
    Dim prot As Boolean, changedHere As Boolean, cloudLocked As Boolean

        dstr = CStr(Gv(d, "date"))
    If Len(dstr) > 10 Then lane = Mid$(dstr, 11) Else lane = ""
    baseD = Left$(dstr, 10)
    If Not (baseD Like "####-##-##") Then Exit Function
    dt = DateSerial(CInt(Left$(baseD, 4)), CInt(Mid$(baseD, 6, 2)), CInt(Right$(baseD, 2)))
    dayNum = Day(dt)

    ' month-scope guard: never pull cloud days older than the earliest day sheet here
    Set firstWs = EarliestDaySheet()
    If Not firstWs Is Nothing Then
        If IsDate(firstWs.Range("M1").Value) Then
            If DateValue(dt) < DateValue(firstWs.Range("M1").Value) Then Exit Function
        End If
    End If

    If CStr(Gv(d, "deleted")) = "1" Then
        nm = SheetNameFor(dayNum, dt, lane)
        If SheetExists(nm) Then
            Application.DisplayAlerts = False
            ThisWorkbook.Worksheets(nm).Delete
            Application.DisplayAlerts = True
            notes = notes & nm & ": deleted" & vbLf
        End If
        Exit Function
    End If

    If Not HasNum(d, "ref") Then
        notes = notes & dstr & ": no driveway ref, skipped" & vbLf
        Exit Function
    End If
    If Not (HasNum(d, "bA") Or HasNum(d, "bB") Or HasNum(d, "dA") Or HasNum(d, "dB")) Then Exit Function

    ref = CLng(d("ref"))
    nm = SheetNameFor(dayNum, dt, lane)
    If HasNum(d, "updatedAt") Then stamp = d("updatedAt")
    cloudLocked = (CStr(Gv(d, "locked")) = "1")

    If SheetExists(nm) Then
        Set ws = ThisWorkbook.Worksheets(nm)
        hasRec = GetSync(dstr, st0, sig0)
        If hasRec And stamp <= st0 Then Exit Function
        If IsLockedSheet(ws) Then
            If cloudLocked Then
                SetSync dstr, stamp, DaySig(ws), True
                notes = notes & nm & ": locked here, not changed" & vbLf
                Exit Function
            End If
            If Not SyncWasLocked(dstr) Then
                notes = notes & nm & ": locked here but the lock is not on the cloud yet, not changed" & vbLf
                Exit Function
            End If
        End If
        If hasRec Then
            changedHere = (DaySig(ws) <> sig0)
        Else
            changedHere = NumOK(ws.Range("C3").Value) Or NumOK(ws.Range("C5").Value)
        End If
        If changedHere Then
            If MsgBox("Day " & nm & " was changed in Excel and on the cloud." & vbLf & vbLf & _
                      "Replace the Excel version with the cloud version?", vbYesNo + vbQuestion) = vbNo Then
                notes = notes & nm & ": kept the Excel version" & vbLf
                Exit Function
            End If
        End If
    Else
        isNew = True
        Set tpl = LatestDaySheet(dayNum, True)
        If tpl Is Nothing Then Set tpl = LatestDaySheet(99999, True)
        If tpl Is Nothing Then Err.Raise vbObjectError + 2, , "No day sheet with the carry-forward formulas (like 002-12-26) was found to copy."
        Set prev = PrevSheet(dayNum, dt, lane)
        Set last = LatestDaySheet(99999, False)
        Application.DisplayAlerts = False
        tpl.Copy After:=last
        Application.DisplayAlerts = True
        Set ws = ActiveSheet
        ws.name = nm
        hard = (prev Is Nothing)
    End If

    prot = ws.ProtectContents
    If prot Then ws.Unprotect SHEET_PASSWORD
    If IsLockedSheet(ws) Then ClearDayLock ws
    FillDay ws, d, ref, dt, prev, hard
    If Not HasButton(ws, "btnSendDay") Then AddButtonsTo ws
    Application.Calculate
    If cloudLocked Then
        SetDayLock ws, prot
    ElseIf prot Then
        ws.Protect SHEET_PASSWORD
    End If
    SetSync dstr, stamp, DaySig(ws), cloudLocked
    If isNew Then ApplyOne = 1 Else ApplyOne = 2
End Function

Private Sub FillDay(ByVal ws As Worksheet, ByVal d As Object, ByVal ref As Long, ByVal dt As Date, _
                    ByVal prev As Worksheet, ByVal hard As Boolean)
    Dim i As Long, r As Long, keys As Variant, addrs As Variant, ends As Variant
    Dim k As String, nm As String, val1 As Double, lane As String
    Dim prevCellB As String, prevCellD As String

    lane = LaneOfSheet(ws)
    ws.Range("M1").Value = dt
    ws.Range("N1").Value = ref
    ws.Range("C3,C5,C8,C10,J4,L4,J10,L10,D18,D19,N19:N25,C20:C28,F20:F28").ClearContents

    keys = Array("bA", "bB", "dA", "dB", "pb", "pd", "rb", "rd", "dipB", "dipD", "tb", "td")
    addrs = Array("C3", "C5", "C8", "C10", "D14", "E14", "J4", "L4", "J10", "L10", "D18", "D19")
    For i = 0 To UBound(keys)
        If HasNum(d, CStr(keys(i))) Then ws.Range(CStr(addrs(i))).Value = d(CStr(keys(i)))
    Next i

    For r = 19 To 25
        If NumOK(ws.Cells(r, "M").Value) Then
            k = "cc" & CLng(ws.Cells(r, "M").Value)
            If HasNum(d, k) Then ws.Cells(r, "N").Value = d(k)
        End If
    Next r

    For i = 1 To 9
        r = 19 + i
        k = "dd" & i & "n"
        If d.Exists(k) Then
            nm = CStr(d(k))
            If Len(nm) > 0 Then
                If InStr("=+-@", Left$(nm, 1)) > 0 Then nm = "'" & nm
                ws.Cells(r, "C").Value = nm
            End If
        End If
        k = "dd" & i & "a"
        If HasNum(d, k) Then ws.Cells(r, "F").Value = d(k)
    Next i

    keys = Array("sbA", "sbB", "sdA", "sdB")
    addrs = Array("C4", "C6", "C9", "C11")
    ends = Array("C3", "C5", "C8", "C10")
    For i = 0 To UBound(keys)
        If HasNum(d, CStr(keys(i))) Then
            SetIfDifferent ws.Range(CStr(addrs(i))), d(CStr(keys(i))), hard
        ElseIf hard Then
            val1 = 0
            If Not prev Is Nothing Then
                If NumOK(prev.Range(CStr(ends(i))).Value) Then val1 = prev.Range(CStr(ends(i))).Value
            End If
            ws.Range(CStr(addrs(i))).Value = val1
        End If
    Next i

    ' Day 1 of month (primary lane) uses previous shift's Physical Dip (J8/L8); Day 2+ uses Book Stock (J7/L7)
    If Day(dt) = 1 And lane = "" Then
        prevCellB = "J8"
        prevCellD = "L8"
    Else
        prevCellB = "J7"
        prevCellD = "L7"
    End If

    ' opening stock in litres (J3 blend, L3 diesel)
    OpeningStock ws.Range("J3"), d, "openB", "odB", "petrol tank", 977, prev, prevCellB, hard
    OpeningStock ws.Range("L3"), d, "openD", "odD", "diesel tank", 233, prev, prevCellD, hard

    If Not prev Is Nothing Then
        If Year(prev.Range("M1").Value) = Year(dt) And Month(prev.Range("M1").Value) = Month(dt) Then
            ws.Range("J15").Formula = "='" & prev.name & "'!M15"
            ws.Range("J16").Formula = "='" & prev.name & "'!M16"
        Else
            ws.Range("J15").Value = 0
            ws.Range("J16").Value = 0
        End If
    Else
        ws.Range("J15").Value = 0
        ws.Range("J16").Value = 0
    End If
End Sub

Private Sub OpeningStock(ByVal c As Range, ByVal d As Object, ByVal litKey As String, ByVal dipKey As String, _
                         ByVal tank As String, ByVal lastRow As Long, ByVal prev As Worksheet, _
                         ByVal prevCell As String, ByVal hard As Boolean)
    Dim v As Double, have As Boolean
    If HasNum(d, litKey) Then
        v = d(litKey): have = True
    ElseIf HasNum(d, dipKey) Then
        v = TankVol(tank, lastRow, CDbl(d(dipKey))): have = True
    End If
    If have Then
        SetIfDifferent c, v, hard
    ElseIf Not prev Is Nothing Then
        c.Formula = "='" & prev.name & "'!" & prevCell
    Else
        c.Value = 0
    End If
End Sub

' writes a typed value over the cell (replacing its formula) only when it differs
Private Sub SetIfDifferent(ByVal c As Range, ByVal v As Double, ByVal force As Boolean)
    Dim cur As Variant
    cur = c.Value
    If force Or IsError(cur) Then
        c.Value = v
    ElseIf NumOK(cur) Then
        If Abs(CDbl(cur) - v) > 0.005 Then c.Value = v
    Else
        c.Value = v
    End If
End Sub

Private Function TankVol(ByVal shName As String, ByVal lastRow As Long, ByVal x As Double) As Double
    Dim a As Variant, i As Long, n As Long
    a = ThisWorkbook.Worksheets(shName).Range("A4:B" & lastRow).Value
    n = UBound(a, 1)
    If x <= a(1, 1) Then TankVol = a(1, 2): Exit Function
    If x >= a(n, 1) Then TankVol = a(n, 2): Exit Function
    For i = 1 To n - 1
        If x >= a(i, 1) And x < a(i + 1, 1) Then
            TankVol = a(i, 2) + (a(i + 1, 2) - a(i, 2)) * (x - a(i, 1)) / (a(i + 1, 1) - a(i, 1))
            Exit Function
        End If
    Next i
End Function

' ---------------------------------------------------------------
'  SHEET HELPERS
' ---------------------------------------------------------------
Private Function IsLockedSheet(ByVal ws As Object) As Boolean
    Dim nm As Object
    On Error Resume Next
    Set nm = ws.Names("DayLocked")
    IsLockedSheet = Not nm Is Nothing
End Function

' sheet must be unprotected. wasProt = whether to protect it again when it is unlocked
Private Sub SetDayLock(ByVal ws As Worksheet, ByVal wasProt As Boolean)
    On Error Resume Next
    ws.Names("DayLocked").Delete
    On Error GoTo 0
    ws.Range(LOCK_CELLS).Locked = True
    ws.Names.Add name:="DayLocked", RefersTo:=IIf(wasProt, "=1", "=2")
    ws.Tab.Color = RGB(192, 57, 43)
    ws.Protect SHEET_PASSWORD
End Sub

' sheet must be unprotected. Returns True if the sheet was protected before it was locked
Private Function ClearDayLock(ByVal ws As Worksheet) As Boolean
    Dim c As Range, v As String
    On Error Resume Next
    v = ws.Names("DayLocked").RefersTo
    ws.Names("DayLocked").Delete
    On Error GoTo 0
    ClearDayLock = (v = "=1")
    For Each c In ws.Range(LOCK_CELLS).Cells
        c.Locked = c.HasFormula
    Next c
    ws.Tab.ColorIndex = xlColorIndexNone
End Function

Private Function SheetByDate(ByVal dstr As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If IsDaySheet(ws) Then
            If IsDate(ws.Range("M1").Value) Then
                If IsoDate(ws.Range("M1").Value) & LaneOfSheet(ws) = dstr Then Set SheetByDate = ws: Exit Function
            End If
        End If
    Next ws
End Function

Private Function HasButton(ByVal ws As Worksheet, ByVal nm As String) As Boolean
    Dim b As Object
    On Error Resume Next
    Set b = ws.Buttons(nm)
    HasButton = Not b Is Nothing
End Function

' puts the eight buttons in columns P-Q at the top of a day sheet (they do not print)
Private Function AddButtonsTo(ByVal ws As Worksheet) As Boolean
    Dim prot As Boolean, b As Object, l As Double, tp As Double, nm As Variant
    prot = ws.ProtectContents
    On Error GoTo Done
    If prot Then ws.Unprotect SHEET_PASSWORD
    For Each nm In Array("btnSendDay", "btnSendAll", "btnGetDays", "btnLock", "btnDelDay", "btnNewDay", "btnImport", "btnNewMonth")
        If HasButton(ws, CStr(nm)) Then ws.Buttons(CStr(nm)).Delete
    Next nm
    l = ws.Range("P1").Left + 4
    tp = ws.Range("P1").Top + 4
    Set b = ws.Buttons.Add(l, tp, 150, 26)
    b.name = "btnSendDay"
    b.Caption = "Send this day"
    b.OnAction = "SendDayToCloud"
    b.PrintObject = False
    Set b = ws.Buttons.Add(l, tp + 32, 150, 26)
    b.name = "btnSendAll"
    b.Caption = "Send all days"
    b.OnAction = "SendAllDaysToCloud"
    b.PrintObject = False
    Set b = ws.Buttons.Add(l, tp + 64, 150, 26)
    b.name = "btnGetDays"
    b.Caption = "Get days from cloud"
    b.OnAction = "GetDaysFromCloud"
    b.PrintObject = False
    Set b = ws.Buttons.Add(l, tp + 96, 150, 26)
    b.name = "btnLock"
    b.Caption = "Lock / unlock day"
    b.OnAction = "ToggleDayLock"
    b.PrintObject = False
    Set b = ws.Buttons.Add(l, tp + 128, 150, 26)
    b.name = "btnDelDay"
    b.Caption = "Delete day"
    b.OnAction = "DeleteDay"
    b.PrintObject = False
    Set b = ws.Buttons.Add(l, tp + 160, 150, 26)
    b.name = "btnNewDay"
    b.Caption = "New sheet"
    b.OnAction = "NewSheet"
    b.PrintObject = False
    Set b = ws.Buttons.Add(l, tp + 192, 150, 26)
    b.name = "btnImport"
    b.Caption = "Import WhatsApp"
    b.OnAction = "ImportWhatsApp"
    b.PrintObject = False
    Set b = ws.Buttons.Add(l, tp + 224, 150, 26)
    b.name = "btnNewMonth"
    b.Caption = "Start new month"
    b.OnAction = "StartNewMonth"
    b.PrintObject = False
    AddButtonsTo = True
Done:
    On Error Resume Next
    If prot Then
        If Not ws.ProtectContents Then ws.Protect SHEET_PASSWORD
    End If
End Function

Private Function IsDaySheet(ByVal ws As Object) As Boolean
    On Error Resume Next
    IsDaySheet = (ws.name Like "###-##-##" Or ws.name Like "###[A-Z]-##-##")
End Function

Private Function SheetNameFor(ByVal ref As Long, ByVal dt As Date, Optional ByVal lane As String = "") As String
    SheetNameFor = Format$(ref, "000") & lane & "-" & Format$(dt, "mm") & "-" & Format$(dt, "yy")
End Function

Private Function LaneOfSheet(ByVal ws As Worksheet) As String
    Dim nm As String
    nm = ws.name
    If Len(nm) >= 4 Then
        If Mid$(nm, 4, 1) Like "[A-Z]" Then LaneOfSheet = Mid$(nm, 4, 1)
    End If
End Function

Private Function PrevSheet(ByVal dayNum As Long, ByVal dt As Date, ByVal lane As String) As Worksheet
    Dim nm As String
    If lane = "" Then
        Set PrevSheet = LatestDaySheet(dayNum, False)
    Else
        If lane = "B" Then nm = SheetNameFor(dayNum, dt, "") Else nm = SheetNameFor(dayNum, dt, Chr$(Asc(lane) - 1))
        If SheetExists(nm) Then Set PrevSheet = ThisWorkbook.Worksheets(nm)
    End If
End Function

Private Function SheetExists(ByVal nm As String) As Boolean
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.name = nm Then SheetExists = True: Exit Function
    Next ws
End Function

' newest day sheet whose number is below beforeRef (needFormula = must carry forward by formula)
Private Function LatestDaySheet(ByVal beforeRef As Long, ByVal needFormula As Boolean) As Worksheet
    Dim ws As Worksheet, r As Long, lp As Long, k As Long, best As Long
    best = -1
    For Each ws In ThisWorkbook.Worksheets
        If IsDaySheet(ws) Then
            r = CLng(Left$(ws.name, 3))
            If r < beforeRef Then
                lp = 0
                If Mid$(ws.name, 4, 1) Like "[A-Z]" Then lp = Asc(Mid$(ws.name, 4, 1)) - 64
                k = r * 100 + lp
                If k > best Then
                    If (Not needFormula) Or ws.Range("C4").HasFormula Then
                        best = k
                        Set LatestDaySheet = ws
                    End If
                End If
            End If
        End If
    Next ws
End Function

Private Function IsoDate(ByVal v As Variant) As String
    IsoDate = Format$(CDate(v), "yyyy-mm-dd")
End Function

Private Function NumOK(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbString Then
        NumOK = (Len(v) > 0 And IsNumeric(v))
    ElseIf VarType(v) = vbBoolean Then
        NumOK = False
    Else
        NumOK = IsNumeric(v)
    End If
End Function

' ---------------------------------------------------------------
'  SYNC BOOKKEEPING (hidden sheet remembers what was last synced)
' ---------------------------------------------------------------
Private Function SyncWs() As Worksheet
    Dim cur As Worksheet
    On Error Resume Next
    Set SyncWs = ThisWorkbook.Worksheets(SYNC_SHEET)
    On Error GoTo 0
    If SyncWs Is Nothing Then
        Set cur = ActiveSheet
        Set SyncWs = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        SyncWs.name = SYNC_SHEET
        SyncWs.Columns(1).NumberFormat = "@"
        SyncWs.Columns(3).NumberFormat = "@"
        SyncWs.Visible = xlSheetVeryHidden
        cur.Activate
    End If
End Function

Private Function GetSync(ByVal dstr As String, ByRef stamp As Double, ByRef sig As String) As Boolean
    Dim f As Range
    Set f = SyncWs().Columns(1).Find(What:=dstr, LookIn:=xlValues, LookAt:=xlWhole)
    If f Is Nothing Then Exit Function
    stamp = Val(CStr(f.Offset(0, 1).Value))
    sig = CStr(f.Offset(0, 2).Value)
    GetSync = True
End Function

Private Function SyncWasLocked(ByVal dstr As String) As Boolean
    Dim f As Range
    Set f = SyncWs().Columns(1).Find(What:=dstr, LookIn:=xlValues, LookAt:=xlWhole)
    If f Is Nothing Then Exit Function
    SyncWasLocked = (CStr(f.Offset(0, 3).Value) = "1")
End Function

Private Sub SetSync(ByVal dstr As String, ByVal stamp As Double, ByVal sig As String, ByVal isLocked As Boolean)
    Dim ws As Worksheet, f As Range, r As Long
    Set ws = SyncWs()
    Set f = ws.Columns(1).Find(What:=dstr, LookIn:=xlValues, LookAt:=xlWhole)
    If f Is Nothing Then
        r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
        If r < 2 Then r = 2
    Else
        r = f.Row
    End If
    ws.Cells(r, 1).Value = dstr
    ws.Cells(r, 2).Value = stamp
    ws.Cells(r, 3).Value = sig
    ws.Cells(r, 4).Value = IIf(isLocked, "1", "")
End Sub

' ---------------------------------------------------------------
'  HTTP
' ---------------------------------------------------------------
Private Function HttpGet(ByVal url As String) As String
    Dim h As Object
    Set h = CreateObject("WinHttp.WinHttpRequest.5.1")
    h.Open "GET", url, False
    h.SetTimeouts 15000, 15000, 30000, 60000
    h.Send
    If h.Status <> 200 Then Err.Raise vbObjectError + 1, , "The cloud answered with HTTP " & h.Status & ". Check the URL and the sharing setting."
    HttpGet = h.ResponseText
End Function

Private Function HttpPost(ByVal url As String, ByVal body As String) As String
    Dim h As Object
    Set h = CreateObject("WinHttp.WinHttpRequest.5.1")
    h.Open "POST", url, False
    h.SetTimeouts 15000, 15000, 30000, 60000
    h.SetRequestHeader "Content-Type", "text/plain;charset=utf-8"
    h.Send body
    If h.Status <> 200 Then Err.Raise vbObjectError + 1, , "The cloud answered with HTTP " & h.Status & ". Check the URL and the sharing setting."
    HttpPost = h.ResponseText
End Function

Private Function ServerNow() As Double
    Dim js As String, p As Long
    js = HttpGet(CLOUD_URL & "?action=ping&key=" & UrlEnc(CLOUD_KEY))
    CheckOk js
    p = InStr(js, """now"":")
    If p = 0 Then Err.Raise vbObjectError + 3, , "No server time in the answer."
    ServerNow = Val(Mid$(js, p + 6, 20))
End Function

Private Sub CheckOk(ByVal js As String)
    Dim p As Long
    If InStr(js, """ok"":true") > 0 Then Exit Sub
    p = InStr(js, """error"":""")
    If p > 0 Then
        Err.Raise vbObjectError + 4, , "The cloud said: " & Mid$(js, p + 9, InStr(p + 9, js, """") - p - 9)
    Else
        Err.Raise vbObjectError + 4, , "Unexpected answer from the cloud: " & Left$(js, 150)
    End If
End Sub

Private Function UrlEnc(ByVal s As String) As String
    Dim i As Long, ch As String, o As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[A-Za-z0-9._~-]" Then
            o = o & ch
        Else
            o = o & "%" & Right$("0" & Hex$(Asc(ch)), 2)
        End If
    Next i
    UrlEnc = o
End Function

Private Function Esc(ByVal s As String) As String
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, vbCr, "\r")
    s = Replace(s, vbLf, "\n")
    s = Replace(s, vbTab, "\t")
    Esc = s
End Function

' ---------------------------------------------------------------
'  TINY JSON READER (flat objects only)
' ---------------------------------------------------------------
Private Function ParseDays(ByVal js As String) As Collection
    Dim res As New Collection, p As Long, d As Object, k As String, v As Variant
    p = InStr(js, """days"":[")
    If p = 0 Then Set ParseDays = res: Exit Function
    p = p + Len("""days"":[")
    Do While p <= Len(js)
        p = SkipWs(js, p)
        Select Case Mid$(js, p, 1)
            Case "{"
                Set d = CreateObject("Scripting.Dictionary")
                p = p + 1
                Do While p <= Len(js)
                    p = SkipWs(js, p)
                    If Mid$(js, p, 1) = "}" Then p = p + 1: Exit Do
                    If Mid$(js, p, 1) = "," Then p = SkipWs(js, p + 1)
                    k = ReadString(js, p)
                    p = SkipWs(js, p)
                    p = SkipWs(js, p + 1)
                    v = ReadValue(js, p)
                    d(k) = v
                Loop
                res.Add d
            Case ","
                p = p + 1
            Case Else
                Exit Do
        End Select
    Loop
    Set ParseDays = res
End Function

Private Function ParseStrArray(ByVal js As String, ByVal key As String) As Collection
    Dim res As New Collection, p As Long
    p = InStr(js, """" & key & """:[")
    If p > 0 Then
        p = p + Len(key) + 4
        Do While p <= Len(js)
            p = SkipWs(js, p)
            Select Case Mid$(js, p, 1)
                Case """": res.Add ReadString(js, p)
                Case ",": p = p + 1
                Case Else: Exit Do
            End Select
        Loop
    End If
    Set ParseStrArray = res
End Function

Private Function SkipWs(ByVal js As String, ByVal p As Long) As Long
    Do While p <= Len(js)
        If InStr(" " & vbCr & vbLf & vbTab, Mid$(js, p, 1)) = 0 Then Exit Do
        p = p + 1
    Loop
    SkipWs = p
End Function

Private Function ReadString(ByVal js As String, ByRef p As Long) As String
    Dim sb As String, ch As String, e As String
    p = p + 1
    Do While p <= Len(js)
        ch = Mid$(js, p, 1)
        If ch = """" Then p = p + 1: Exit Do
        If ch = "\" Then
            e = Mid$(js, p + 1, 1)
            Select Case e
                Case "n": sb = sb & vbLf
                Case "t": sb = sb & vbTab
                Case "r": sb = sb & vbCr
                Case "u": sb = sb & ChrW(CLng("&H" & Mid$(js, p + 2, 4))): p = p + 4
                Case Else: sb = sb & e
            End Select
            p = p + 2
        Else
            sb = sb & ch
            p = p + 1
        End If
    Loop
    ReadString = sb
End Function

Private Function ReadValue(ByVal js As String, ByRef p As Long) As Variant
    Dim q As Long, tok As String
    If Mid$(js, p, 1) = """" Then
        ReadValue = ReadString(js, p)
    Else
        q = p
        Do While q <= Len(js)
            If InStr(",}]", Mid$(js, q, 1)) > 0 Then Exit Do
            q = q + 1
        Loop
        tok = Trim$(Mid$(js, p, q - p))
        p = q
        Select Case tok
            Case "null": ReadValue = Empty
            Case "true": ReadValue = True
            Case "false": ReadValue = False
            Case Else: ReadValue = Val(tok)
        End Select
    End If
End Function

Private Function Gv(ByVal d As Object, ByVal k As String) As Variant
    If d.Exists(k) Then Gv = d(k)
End Function

Private Function HasNum(ByVal d As Object, ByVal k As String) As Boolean
    If d.Exists(k) Then HasNum = (VarType(d(k)) = vbDouble)
End Function

Private Function RefOf(ByVal d As Object) As Double
    If HasNum(d, "ref") Then RefOf = d("ref") Else RefOf = 999999
End Function




' =====================================================================
'  NEW SHEET   create a day or lane sheet (you type the full name)
'  Replaces the earlier "NewDay". Paste into Module3.
' =====================================================================
Sub NewSheet()
    Dim name As String, parts() As String, dayPart As String, lane As String
    Dim dayNum As Long, mm As Long, yy As Long, dt As Date, ch As String, i As Long
    Dim prev As Worksheet, tpl As Worksheet, lastWs As Worksheet, newWs As Worksheet
    Dim refVal As Long, nm As String

    name = Trim$(InputBox("Enter the new sheet name (e.g. 009-12-26 or 009B-12-26):", "New sheet"))
    If name = "" Then Exit Sub

    parts = Split(name, "-")
    If UBound(parts) < 2 Then
        MsgBox "Name must look like 009-12-26 or 009B-12-26.", vbExclamation
        Exit Sub
    End If
    dayPart = Trim$(parts(0))
    mm = Val(parts(1))
    yy = Val(parts(2))
    If yy < 100 Then yy = yy + 2000
    If yy < 2000 Or yy > 2100 Then
        MsgBox "Invalid year.", vbExclamation
        Exit Sub
    End If

    ' parse the day number, then the optional lane letter
    dayNum = 0
    lane = ""
    For i = 1 To Len(dayPart)
        ch = Mid$(dayPart, i, 1)
        If ch >= "0" And ch <= "9" Then
            dayNum = dayNum * 10 + (Asc(ch) - 48)
        Else
            lane = Mid$(dayPart, i)
            Exit For
        End If
    Next i

    If dayNum < 1 Or dayNum > 31 Or mm < 1 Or mm > 12 Then
        MsgBox "Invalid day number or month.", vbExclamation
        Exit Sub
    End If
    dt = DateSerial(yy, mm, dayNum)
    nm = Format$(dayNum, "000") & lane & "-" & Format$(mm, "00") & "-" & Format$(yy Mod 100, "00")

    If Not (nm Like "###-##-##" Or nm Like "###[A-Z]-##-##") Then
        MsgBox "Invalid sheet name: " & nm, vbExclamation
        Exit Sub
    End If
    If SheetExists(nm) Then
        MsgBox "Sheet " & nm & " already exists.", vbExclamation
        Exit Sub
    End If

    ' previous sheet (for ref +1 and the monthly cumulative)
    Set prev = PrevSheet(dayNum, dt, lane)
    If prev Is Nothing Then
        refVal = 1
    Else
        refVal = CLng(Val(prev.Range("N1").Value)) + 1
    End If

    ' template + placement
    Set lastWs = LatestDaySheet(99999, False)
    Set tpl = FindFormulaSheet()
    If tpl Is Nothing Then Set tpl = lastWs
    If lastWs Is Nothing Then
        MsgBox "No day sheet found to copy from. Create a template day sheet first.", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    tpl.Copy After:=lastWs
    Application.DisplayAlerts = True
    Set newWs = ActiveSheet
    newWs.name = nm

    ' fresh day: clear the inputs
    newWs.Range("C3,C5,C8,C10,D14,E14,J4,L4,J10,L10,D18,D19,C20:C28,F20:F28,N19:N25").ClearContents

    ' date + ref
    newWs.Range("M1").Value = dt
    newWs.Range("N1").Value = refVal

    ' monthly cumulative
    If Not prev Is Nothing Then
        newWs.Range("J15").Formula = "='" & prev.name & "'!M15"
        newWs.Range("J16").Formula = "='" & prev.name & "'!M16"
    Else
        newWs.Range("J15").Value = 0
        newWs.Range("J16").Value = 0
    End If

    If Not HasButton(newWs, "btnSendDay") Then AddButtonsTo newWs

    Application.ScreenUpdating = True
    Application.Calculate
    newWs.Activate
    MsgBox "Created " & nm & " (date " & Format$(dt, "dd/mm/yyyy") & ", ref " & refVal & ").", vbInformation
End Sub


' =====================================================================
'  IMPORT WHATSAPP   fill the CURRENT day sheet from a pasted report
'  Replaces the earlier auto-create version. Paste into Module3.
' =====================================================================
Sub ImportWhatsApp()
    Dim ws As Worksheet, txt As String, lines() As String, i As Long, line As String, low As String
    Dim dt As Date, pb As Double, pd As Double, rb As Double, rd As Double
    Dim bA As Double, bB As Double, dA As Double, dB As Double, dipB As Double, dipD As Double
    Dim ddN(1 To 9) As String, ddA(1 To 9) As Double, nDd As Long
    Dim sec As String, ci As Long, lab As String, v As Double

    Set ws = ActiveSheet
    If Not IsDaySheet(ws) Then
        MsgBox "Open a day sheet first (e.g. 009-12-26).", vbExclamation
        Exit Sub
    End If

      ' read the report from the clipboard (the InputBox is single-line and loses the rest)
    txt = ClipboardText()
    If Trim$(txt) = "" Then
        MsgBox "Nothing on the clipboard." & vbLf & vbLf & _
               "Copy the WhatsApp report first (select it and press Ctrl+C), then run Import WhatsApp again.", vbExclamation
        Exit Sub
    End If
    If InStr(LCase$(txt), "sales for") = 0 Then
        MsgBox "The clipboard does not look like a WhatsApp report." & vbLf & vbLf & _
               "Copy the report first (select it and press Ctrl+C), then run Import WhatsApp.", vbExclamation
        Exit Sub
    End If
    txt = Replace(Replace(txt, vbCrLf, vbLf), vbCr, vbLf)
    lines = Split(txt, vbLf)
    sec = ""
    For i = LBound(lines) To UBound(lines)
        line = Trim$(Replace(Replace(lines(i), vbCr, ""), "*", ""))
        If line = "" Then GoTo cont
        low = LCase$(line)
        If Left$(low, 9) = "sales for" Then
            dt = ParseReportDate(line)
        ElseIf Left$(low, 14) = "product prices" Then
            sec = "pr"
        ElseIf Left$(low, 16) = "product receipts" Then
            sec = "rc"
        ElseIf Left$(low, 13) = "product sales" Then
            sec = "sl"
        ElseIf Left$(low, 9) = "drawdowns" Then
            sec = "dd"
        ElseIf Left$(low, 13) = "pump readings" Then
            sec = "pm"
        ElseIf Left$(low, 10) = "dips in cm" Then
            sec = "dc"
        ElseIf Left$(low, 12) = "product dips" Then
            sec = "dl"
        ElseIf Left$(low, 14) = "tank variances" Then
            sec = "vr"
        ElseIf Left$(low, 12) = "driveway ref" Then
            ' ignore (ref already set by New sheet)
        ElseIf Left$(low, 7) = "banking" Then
            ' ignore (derived)
        Else
            ci = InStr(line, ":")
            If ci > 0 Then
                lab = LCase$(Trim$(Left$(line, ci - 1)))
                v = ExtractNum(Mid$(line, ci + 1))
                If sec = "dd" Then
                    If nDd < 9 Then
                        nDd = nDd + 1
                        ddN(nDd) = Trim$(Left$(line, ci - 1))
                        ddA(nDd) = v
                    End If
                                ElseIf sec = "pr" Then
                    If lab Like "blend*" Then
                        pb = v
                    ElseIf lab Like "diesel*" Then
                        pd = v
                    End If
                ElseIf sec = "rc" Then
                    If lab Like "blend*" Then
                        rb = v
                    ElseIf lab Like "diesel*" Then
                        rd = v
                    End If
                ElseIf sec = "dc" Then
                    If lab Like "blend*" Then
                        dipB = v
                    ElseIf lab Like "diesel*" Then
                        dipD = v
                    End If
                ElseIf sec = "pm" Then
                    If lab Like "blend a*" Then
                        bA = v
                    ElseIf lab Like "blend b*" Then
                        bB = v
                    ElseIf lab Like "diesel a*" Then
                        dA = v
                    ElseIf lab Like "diesel b*" Then
                        dB = v
                    End If
                End If
            End If
        End If
cont:
    Next i

    If dt = 0 Then
        MsgBox "Could not find the date line ('Sales for: dd/mm/yy').", vbExclamation
        Exit Sub
    End If

    ' warn if the report date doesn't match this sheet's date
    If IsDate(ws.Range("M1").Value) Then
        If DateValue(dt) <> DateValue(ws.Range("M1").Value) Then
            If MsgBox("The report date (" & Format$(dt, "dd/mm/yyyy") & ") does not match this sheet's date (" & Format$(ws.Range("M1").Value, "dd/mm/yyyy") & ")." & vbLf & vbLf & "Import anyway?", vbYesNo + vbExclamation) = vbNo Then Exit Sub
        End If
    End If

    If bA = 0 And bB = 0 And dA = 0 And dB = 0 Then
        MsgBox "Could not find the pump readings (Blend A / B, Diesel A / B).", vbExclamation
        Exit Sub
    End If

    ' fill the values (leaves N1 / ref untouched)
    If bA <> 0 Then ws.Range("C3").Value = bA
    If bB <> 0 Then ws.Range("C5").Value = bB
    If dA <> 0 Then ws.Range("C8").Value = dA
    If dB <> 0 Then ws.Range("C10").Value = dB
    If pb <> 0 Then ws.Range("D14").Value = pb
    If pd <> 0 Then ws.Range("E14").Value = pd
    If rb <> 0 Then ws.Range("J4").Value = rb
    If rd <> 0 Then ws.Range("L4").Value = rd
    If dipB <> 0 Then ws.Range("J10").Value = dipB
    If dipD <> 0 Then ws.Range("L10").Value = dipD
    For i = 1 To nDd
        If Len(ddN(i)) > 0 Then
            If InStr("=+-@", Left$(ddN(i), 1)) > 0 Then ddN(i) = "'" & ddN(i)
            ws.Cells(19 + i, "C").Value = ddN(i)
        End If
        If ddA(i) <> 0 Then ws.Cells(19 + i, "F").Value = ddA(i)
    Next i

    Application.Calculate
    ws.Activate
    MsgBox "Imported into " & ws.name & ".", vbInformation
End Sub


' =====================================================================
'  Helpers
' =====================================================================
Private Function ExtractNum(ByVal s As String) As Double
    Dim i As Long, c As String, r As String
    r = ""
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If (c >= "0" And c <= "9") Or c = "." Or c = "-" Then r = r & c
    Next i
    If r = "" Or r = "-" Or r = "." Then ExtractNum = 0 Else ExtractNum = Val(r)
End Function

Private Function ParseReportDate(ByVal line As String) As Date
    Dim s As String, p As Long, parts() As String, dd As Long, mm As Long, yy As Long
    s = line
    p = InStr(s, ":")
    If p > 0 Then s = Trim$(Mid$(s, p + 1))
    s = Replace(s, ".", "/")
    parts = Split(s, "/")
    If UBound(parts) < 2 Then ParseReportDate = 0: Exit Function
    dd = Val(parts(0)): mm = Val(parts(1)): yy = Val(parts(2))
    If yy < 100 Then yy = yy + 2000
    If dd < 1 Or dd > 31 Or mm < 1 Or mm > 12 Then ParseReportDate = 0: Exit Function
    ParseReportDate = DateSerial(yy, mm, dd)
End Function

Private Function FindFormulaSheet() As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If IsDaySheet(ws) Then
            If ws.Range("C4").HasFormula Then Set FindFormulaSheet = ws: Exit Function
        End If
    Next ws
End Function

' text currently on the Windows clipboard (multi-line safe)
Private Function ClipboardText() As String
    Dim d As Object
    On Error Resume Next
    Set d = CreateObject("New:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
    If d Is Nothing Then Exit Function
    d.GetFromClipboard
    ClipboardText = d.GetText
    On Error GoTo 0
End Function




Sub RemoveStrayButtons()
    Dim ws As Worksheet, i As Long, n As Long, pl As Double, cap As String
    Dim wasProt As Boolean
    For Each ws In ThisWorkbook.Worksheets
        If IsDaySheet(ws) Then
            wasProt = ws.ProtectContents
            ws.Unprotect SHEET_PASSWORD
            pl = ws.Range("P1").Left
            For i = ws.Buttons.Count To 1 Step -1
                With ws.Buttons(i)
                    cap = LCase$(Trim$(.Caption))
                    If (cap = "new sheet" Or cap = "import whatsapp") And .Left < pl Then
                        .Delete
                        n = n + 1
                    End If
                End With
            Next i
            If wasProt Then ws.Protect SHEET_PASSWORD
        End If
    Next ws
    MsgBox "Removed " & n & " stray button(s)." & vbLf & vbLf & "Your WhatsApp button was left alone.", vbInformation
End Sub




' =====================================================================
'  START NEW MONTH   archives old month, keeps last day as anchor,
'                    creates 001-MM-YY (with Day-1 physical dip J8/L8),
'                    and regenerates BLEND IMPLANT & DIESEL IMPLANT
' =====================================================================
Sub StartNewMonth()
    Dim lastAnchor As Worksheet, prevDt As Date, nextDt As Date
    Dim newMm As Long, newYy As Long, newSuffix As String, anchorName As String
    Dim ws As Worksheet, toDel As New Collection, v As Variant
    Dim newWs As Worksheet, refVal As Long, bakPath As String
    Dim lastDay As Long, newName As String, sw As Worksheet, r As Long, aKey As String
    Dim ok As Boolean, errNum As Long, errDesc As String

    Set lastAnchor = LatestPrimaryDaySheet()
    If lastAnchor Is Nothing Then Set lastAnchor = LatestDaySheet(99999, False)
    If lastAnchor Is Nothing Or Not IsDate(lastAnchor.Range("M1").Value) Then
        MsgBox "No completed day sheet was found to carry forward from.", vbExclamation
        Exit Sub
    End If

    prevDt = CDate(lastAnchor.Range("M1").Value)
    nextDt = DateSerial(Year(prevDt), Month(prevDt) + 1, 1)
    lastDay = Day(DateSerial(Year(prevDt), Month(prevDt) + 1, 0))
    If Day(prevDt) <> lastDay Then
        If MsgBox("The latest day sheet is " & Format$(prevDt, "dd mmm yyyy") & ", which is not the last day of " & Format$(prevDt, "mmmm yyyy") & "." & vbLf & vbLf & _
                  "Continuing will archive " & Format$(prevDt, "mmmm yyyy") & " and delete every other day sheet, including the earlier days of that month." & vbLf & vbLf & _
                  "Start " & Format$(nextDt, "mmmm yyyy") & " anyway?", vbYesNo + vbExclamation, "Start New Month") = vbNo Then Exit Sub
    End If

    newMm = Month(nextDt)
    newYy = Year(nextDt) Mod 100
    newSuffix = "-" & Format$(newMm, "00") & "-" & Format$(newYy, "00")
    anchorName = lastAnchor.name
    newName = "001" & newSuffix

    If SheetExists(newName) Then
        MsgBox "Sheet " & newName & " already exists. Nothing was changed.", vbExclamation
        Exit Sub
    End If

    If MsgBox("Start new month " & Format$(nextDt, "mmmm yyyy") & " (" & Format$(nextDt, "mm-yy") & ")?" & vbLf & vbLf & _
              "1. Saves a backup copy of the current month first" & vbLf & _
              "2. Locks " & anchorName & " and removes older day sheets" & vbLf & _
              "3. Creates " & newName & " (Day 1 opening stock = physical dip J8/L8)" & vbLf & _
              "4. Updates BLEND IMPLANT and DIESEL IMPLANT for " & Format$(nextDt, "mmmm yyyy"), _
              vbYesNo + vbQuestion, "Start New Month") = vbNo Then Exit Sub

    ' 1. Save archive backup if workbook already has a saved path
    If Len(ThisWorkbook.Path) > 0 Then
        bakPath = ThisWorkbook.Path & "\Jerera_" & Format$(prevDt, "mm-yy") & "_FINAL_" & Format$(Now, "yyyymmdd_hhnn") & ".xlsm"
        On Error Resume Next
        ThisWorkbook.SaveCopyAs bakPath
        On Error GoTo 0
    End If

    On Error GoTo CleanUp
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ' 2. Lock anchor sheet (final day of old month)
    If Not IsLockedSheet(lastAnchor) Then
        If lastAnchor.ProtectContents Then lastAnchor.Unprotect SHEET_PASSWORD
        SetDayLock lastAnchor, True
    End If

    ' Freeze the anchor's carry-forward formulas to values before the sheets they
    ' point at are deleted, otherwise the archived anchor would show #REF!
    If lastAnchor.ProtectContents Then lastAnchor.Unprotect SHEET_PASSWORD
    FreezeAnchor lastAnchor

    ' 3. Delete all day sheets except the final anchor sheet
    For Each ws In ThisWorkbook.Worksheets
        If IsDaySheet(ws) And ws.name <> anchorName Then
            toDel.Add ws.name
        End If
    Next ws
    For Each v In toDel
        ThisWorkbook.Worksheets(CStr(v)).Delete
    Next v

    ' Clear old _SYNC entries except anchor
    Set sw = SyncWs()
    aKey = IsoDate(lastAnchor.Range("M1").Value) & LaneOfSheet(lastAnchor)
    For r = sw.Cells(sw.Rows.Count, 1).End(xlUp).Row To 2 Step -1
        If CStr(sw.Cells(r, 1).Value) <> aKey Then sw.Rows(r).Delete
    Next r

    ' 4. Create Day 1 of the new month (001-MM-YY)
    refVal = CLng(Val(lastAnchor.Range("N1").Value)) + 1
    lastAnchor.Copy After:=lastAnchor
    Set newWs = ActiveSheet
    newWs.name = newName
    If IsLockedSheet(newWs) Then ClearDayLock newWs
    SetDayLock lastAnchor, True

    newWs.Range("C3,C5,C8,C10,D14,E14,J4,L4,J10,L10,D18,D19,C20:C28,F20:F28,N19:N25").ClearContents
    newWs.Range("M1").Value = nextDt
    newWs.Range("N1").Value = refVal
    newWs.Range("D14").Value = lastAnchor.Range("D14").Value
    newWs.Range("E14").Value = lastAnchor.Range("E14").Value

    ' Pump opening meters carry forward from anchor closing meters
    newWs.Range("C4").Formula = "='" & anchorName & "'!C3"
    newWs.Range("C6").Formula = "='" & anchorName & "'!C5"
    newWs.Range("C9").Formula = "='" & anchorName & "'!C8"
    newWs.Range("C11").Formula = "='" & anchorName & "'!C10"

    ' DAY-1 RULE: Opening stock = previous month's final PHYSICAL DIP (J8 / L8)
    newWs.Range("J3").Formula = "='" & anchorName & "'!J8"
    newWs.Range("L3").Formula = "='" & anchorName & "'!L8"

    ' Reset monthly cumulative variance
    newWs.Range("J15").Value = 0
    newWs.Range("J16").Value = 0
    If Not HasButton(newWs, "btnSendDay") Then AddButtonsTo newWs

    ' 5. Rebuild BLEND IMPLANT & DIESEL IMPLANT for the new month
    RebuildImplantSheet "BLEND IMPLANT", "BLEND", nextDt, anchorName, "J8"
    RebuildImplantSheet "DIESEL IMPLANT", "DIESEL", nextDt, anchorName, "L8"

    ok = True

CleanUp:
    If Not ok Then
        errNum = Err.Number
        errDesc = Err.Description
    End If
    On Error Resume Next
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.Calculate
    On Error GoTo 0
    If Not ok Then
        MsgBox "Start New Month stopped on an error:" & vbLf & errDesc & " (" & errNum & ")" & vbLf & vbLf & _
               "Check the workbook before running it again.", vbCritical, "Start New Month"
        Exit Sub
    End If

    newWs.Activate

    MsgBox "New month " & Format$(nextDt, "mmmm yyyy") & " is ready!" & vbLf & _
           "Created " & newName & " (Opening Stock linked to " & anchorName & " physical dip)." & _
           IIf(Len(bakPath) > 0, vbLf & vbLf & "Backup saved to:" & vbLf & bakPath, ""), vbInformation
End Sub

' newest day sheet on the primary lane (no lane letter like B/C/D)
Private Function LatestPrimaryDaySheet() As Worksheet
    Dim ws As Worksheet, r As Long, k As Long, best As Long
    best = -1
    For Each ws In ThisWorkbook.Worksheets
        If IsDaySheet(ws) Then
            If LaneOfSheet(ws) = "" Then
                r = CLng(Left$(ws.name, 3))
                k = r * 100
                If k > best Then
                    best = k
                    Set LatestPrimaryDaySheet = ws
                End If
            End If
        End If
    Next ws
End Function

' earliest day sheet by its M1 date, any lane
Private Function EarliestDaySheet() As Worksheet
    Dim ws As Worksheet, curDt As Date, bestDt As Date, have As Boolean

    For Each ws In ThisWorkbook.Worksheets
        If IsDaySheet(ws) Then
            If IsDate(ws.Range("M1").Value) Then
                curDt = DateValue(ws.Range("M1").Value)
                If (Not have) Or curDt < bestDt Then
                    bestDt = curDt
                    Set EarliestDaySheet = ws
                    have = True
                End If
            End If
        End If
    Next ws
End Function

' turn the anchor's carry-forward formulas into plain values (sheet must be unprotected)
Private Sub FreezeAnchor(ByVal ws As Worksheet)
    Dim c As Range, addrs As Variant, i As Long
    addrs = Array("C4", "C6", "C9", "C11", "J3", "L3", "J15", "J16")
    Application.Calculate
    For i = 0 To UBound(addrs)
        Set c = ws.Range(CStr(addrs(i)))
        If c.HasFormula Then c.Value = c.Value
    Next i
End Sub

Private Sub RebuildImplantSheet(ByVal shName As String, ByVal prodLabel As String, ByVal firstDt As Date, _
                                ByVal anchorName As String, ByVal dipCell As String)
    Dim ws As Worksheet, daysInMo As Long, endDt As Date, r As Long, d As Long
    Dim sName As String, curDt As Date, lastDataRow As Long, totRow As Long
    Dim recCol As String, salesCol As String, prot As Boolean

    If Not SheetExists(shName) Then Exit Sub
    Set ws = ThisWorkbook.Worksheets(shName)
    prot = ws.ProtectContents
    If prot Then ws.Unprotect SHEET_PASSWORD

    On Error GoTo Fail

    daysInMo = Day(DateSerial(Year(firstDt), Month(firstDt) + 1, 0))
    endDt = DateSerial(Year(firstDt), Month(firstDt), daysInMo)

    If UCase$(prodLabel) = "BLEND" Then
        recCol = "J4": salesCol = "D13"
    Else
        recCol = "L4": salesCol = "E13"
    End If

    ' Header month-ending date (H3)
    ws.Range("H3").Value = endDt

    ' Row 6: previous month closing physical dip anchor
    ws.Range("A6").Value = firstDt - 1
    ws.Range("D6").Formula = "='" & anchorName & "'!" & dipCell

    ' Clear old daily + totals rows from row 7 downward
    ws.Range("A7:J50").ClearContents

    For d = 1 To daysInMo
        r = 6 + d
        curDt = DateSerial(Year(firstDt), Month(firstDt), d)
        sName = Format$(d, "000") & "-" & Format$(firstDt, "mm-yy")

        ws.Cells(r, "A").Value = curDt
        ws.Cells(r, "B").Formula = "=D" & (r - 1)
        ws.Cells(r, "C").Formula = "=IFERROR('" & sName & "'!" & recCol & ",0)"
        ws.Cells(r, "D").Formula = "=IFERROR('" & sName & "'!" & dipCell & ",0)"
        ws.Cells(r, "E").Formula = "=IF(D" & r & "=0,0,B" & r & "+C" & r & "-D" & r & ")"
        If d = 1 Then
            ws.Cells(r, "F").Formula = "=E" & r
        Else
            ws.Cells(r, "F").Formula = "=F" & (r - 1) & "+E" & r
        End If
        ws.Cells(r, "G").Formula = "=IFERROR('" & sName & "'!" & salesCol & ",0)"
        ws.Cells(r, "H").Formula = "=IF(D" & r & "=0,0,G" & r & "-E" & r & ")"
        If d = 1 Then
            ws.Cells(r, "I").Formula = "=H" & r
        Else
            ws.Cells(r, "I").Formula = "=I" & (r - 1) & "+H" & r
        End If
        ws.Cells(r, "J").Value = sName
    Next d

    lastDataRow = 6 + daysInMo
    totRow = lastDataRow + 1

    ws.Cells(totRow, "A").Value = "Totals"
    ws.Cells(totRow, "C").Formula = "=SUM(C7:C" & lastDataRow & ")"
    ws.Cells(totRow, "G").Formula = "=SUM(G7:G" & lastDataRow & ")"
    ws.Cells(totRow, "H").Formula = "=SUM(H7:H" & lastDataRow & ")"
    ws.Cells(totRow, "I").Formula = "=IFERROR(H" & totRow & "/G" & totRow & ",0)"

    ws.Cells(totRow + 2, "A").Value = "TOTAL  VARIANCE (IN LITRES)        :"
    ws.Cells(totRow + 2, "C").Formula = "=H" & totRow
    ws.Cells(totRow + 3, "A").Value = "PERCENTAGE VARIANCE           :"
    ws.Cells(totRow + 3, "C").Formula = "=I" & totRow
    ws.Cells(totRow + 4, "A").Value = "SITE MANAGER/SUPERVISOR :"
    ws.Cells(totRow + 4, "C").Value = "A.CHIBWE"
    ws.Cells(totRow + 4, "E").Value = "DATE :"
    ws.Cells(totRow + 4, "F").Value = endDt

    If prot Then ws.Protect SHEET_PASSWORD
    Exit Sub
Fail:
    If prot Then ws.Protect SHEET_PASSWORD
    Err.Raise Err.Number, , Err.Description
End Sub