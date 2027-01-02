Attribute VB_Name = "Radar"
Option Explicit

' =====================================================================
' Radar module  (2027-01-02)
' ---------------------------------------------------------------------
' Imports a GT_radar_YYYY-MM-DD.csv (made by lastz_pull.py) into its own
' three sheets. NOTHING else in the workbook reads these sheets or calls
' this module, so if LastZ Radar ever disappears, nothing breaks: you just
' stop importing. To remove it completely: delete this module and the
' three Radar sheets.
'
' Sheets (created automatically on the first import):
'   Radar          the latest import, one row per player (replaced each time)
'   Radar IDs      game UID -> your Player ID. PERMANENT, never cleared.
'                  Fill or fix column B (Player ID) by hand when needed.
'   Radar History  one row per player per import date (power over time).
'                  Re-importing the same date replaces that date's rows.
'   Radar Squads   latest squads, one row per squad (replaced each time).
'                  Filled automatically when GT_squads_detail_<same date>.csv
'                  sits in the same folder as the GT_radar CSV you pick.
'
' Matching (never guesses):
'   1) UID already has a Player ID in Radar IDs        -> use it ("UID")
'   2) the game name or a previous name, decorations stripped, equals
'      exactly ONE Roster name/AKA                     -> use it ("auto-name"),
'                                                         saved to Radar IDs
'   3) anything else                                   -> "NEEDS ID", row
'                                                         highlighted yellow
' After the first import, everyone you've matched is matched by UID,
' so renames can't break it.
'
' Sheet names contain no " - ", so the weekly-sheet macros ignore them.
' =====================================================================

Private Const SH_RADAR As String = "Radar"
Private Const SH_IDS As String = "Radar IDs"
Private Const SH_HIST As String = "Radar History"
Private Const SH_SQ As String = "Radar Squads"
Private Const AMBIG As String = "#AMBIGUOUS#"

Public Sub ImportRadarCSV()
    Dim f As Variant
    Dim csvRows As Collection
    Dim hdr As Variant, rec As Variant
    Dim col As Object
    Dim wsR As Worksheet, wsI As Worksheet, wsH As Worksheet, wsRoster As Worksheet
    Dim idToName As Object, nameToID As Object
    Dim uidToPID As Object, uidToRow As Object, seenPID As Object
    Dim i As Long, r As Long, outRow As Long, idsLast As Long, histRow As Long
    Dim uid As String, gameName As String, prevNames As String
    Dim pid As String, how As String, renamed As String, rankTxt As String
    Dim pullDateTxt As String, pullDate As Variant
    Dim nUID As Long, nAuto As Long, nNeed As Long, nRows As Long
    Dim needList As String, renameList As String, dupList As String, msg As String
    Dim oldEvents As Boolean, oldScreen As Boolean, oldCalc As XlCalculation
    Dim sqPath As String, sqMsg As String

    ' ---------- pick and read the file ----------
    f = Application.GetOpenFilename("CSV files (*.csv),*.csv", , "Pick the GT_radar CSV to import")
    If VarType(f) = vbBoolean Then Exit Sub

    If InStr(1, Mid$(f, InStrRev(f, "\") + 1), "GT_radar", vbTextCompare) = 0 Then
        If MsgBox("That file isn't named GT_radar_... (the squads files won't work here)." & vbCrLf & _
                  "Import it anyway?", vbYesNo + vbExclamation, "Radar") <> vbYes Then Exit Sub
    End If

    On Error GoTo ReadFail
    Set csvRows = ParseCsv(ReadUtf8(CStr(f)))
    On Error GoTo 0

    If csvRows.count < 2 Then
        MsgBox "The file has no data rows. Nothing was changed.", vbExclamation, "Radar"
        Exit Sub
    End If

    hdr = csvRows(1)
    Set col = CreateObject("Scripting.Dictionary")
    col.CompareMode = vbTextCompare
    For i = LBound(hdr) To UBound(hdr)
        col(Trim$(CStr(hdr(i)))) = i
    Next i
    If Not (col.Exists("UID") And col.Exists("Player Name")) Then
        MsgBox "This doesn't look like a GT_radar CSV (no UID / Player Name columns)." & vbCrLf & _
               "Nothing was changed.", vbExclamation, "Radar"
        Exit Sub
    End If

    On Error Resume Next
    Set wsRoster = ThisWorkbook.Worksheets("Roster")
    On Error GoTo 0
    If wsRoster Is Nothing Then
        MsgBox "No sheet named 'Roster'. Nothing was changed.", vbCritical, "Radar"
        Exit Sub
    End If

    pullDateTxt = Fld(csvRows(2), col, "Date")
    pullDate = IsoToDate(pullDateTxt)
    If IsEmpty(pullDate) Then
        MsgBox "Couldn't read the Date column (expected YYYY-MM-DD). Nothing was changed.", vbExclamation, "Radar"
        Exit Sub
    End If

    ' ---------- set up ----------
    oldEvents = Application.EnableEvents
    oldScreen = Application.ScreenUpdating
    oldCalc = Application.Calculation
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo CleanFail

    Set wsR = GetOrMakeSheet(SH_RADAR)
    Set wsI = GetOrMakeSheet(SH_IDS)
    Set wsH = GetOrMakeSheet(SH_HIST)

    wsR.Range("A1:R1").Value = Array("Player ID", "Roster Name", "Game Name", "UID", "Matched By", _
        "Renamed Since Last Run", "Previous Names", "Rank", "HQ Level", "Power", _
        "Buildings Power", "Science Power", "Army Power", "Heroes Power", "Vehicle Power", _
        "Kills", "Joined (most recent)", "Pulled")
    If Trim$(CStr(wsI.Range("A1").Value)) = "" Then
        wsI.Range("A1:F1").Value = Array("UID", "Player ID", "Match Source", "Last Game Name", _
                                         "First Seen", "Notes")
    End If
    If Trim$(CStr(wsH.Range("A1").Value)) = "" Then
        wsH.Range("A1:H1").Value = Array("Date", "Player ID", "UID", "Game Name", "Power", _
                                         "Rank", "HQ Level", "Army Power")
    End If
    wsR.Rows(1).Font.Bold = True
    wsI.Rows(1).Font.Bold = True
    wsH.Rows(1).Font.Bold = True

    ' UIDs are 16 digits: store as text or Excel rounds them
    wsR.Columns("D").NumberFormat = "@"
    wsI.Columns("A").NumberFormat = "@"
    wsI.Columns("B").NumberFormat = "@"
    wsH.Columns("C").NumberFormat = "@"
    wsR.Columns("A").NumberFormat = "@"
    wsH.Columns("B").NumberFormat = "@"

    ' Roster lookups
    BuildRosterMaps wsRoster, idToName, nameToID

    ' Radar IDs lookups
    Set uidToPID = CreateObject("Scripting.Dictionary")
    Set uidToRow = CreateObject("Scripting.Dictionary")
    idsLast = wsI.Cells(wsI.Rows.count, "A").End(xlUp).Row
    For r = 2 To idsLast
        uid = CleanUID(SafeText(wsI.Cells(r, "A").Value))
        If uid <> "" Then
            If Not uidToRow.Exists(uid) Then
                uidToRow.Add uid, r
                uidToPID.Add uid, PidText(SafeText(wsI.Cells(r, "B").Value))
            End If
        End If
    Next r
    If idsLast < 1 Then idsLast = 1

    ' Clear the previous import
    r = wsR.Cells(wsR.Rows.count, "A").End(xlUp).Row
    If wsR.Cells(wsR.Rows.count, "C").End(xlUp).Row > r Then r = wsR.Cells(wsR.Rows.count, "C").End(xlUp).Row
    If r >= 2 Then
        wsR.Range(wsR.Cells(2, 1), wsR.Cells(r, 18)).ClearContents
        wsR.Range(wsR.Cells(2, 1), wsR.Cells(r, 18)).Interior.ColorIndex = xlNone
    End If

    ' Remove this date's rows from history (re-import = replace)
    histRow = wsH.Cells(wsH.Rows.count, "A").End(xlUp).Row
    For r = histRow To 2 Step -1
        If IsDate(wsH.Cells(r, "A").Value) Then
            If Format$(wsH.Cells(r, "A").Value, "yyyy-mm-dd") = pullDateTxt Then wsH.Rows(r).Delete
        End If
    Next r
    histRow = wsH.Cells(wsH.Rows.count, "A").End(xlUp).Row

    ' ---------- import ----------
    Set seenPID = CreateObject("Scripting.Dictionary")
    outRow = 1

    For i = 2 To csvRows.count
        rec = csvRows(i)
        uid = CleanUID(Fld(rec, col, "UID"))
        If uid = "" Then GoTo NextRec

        gameName = Fld(rec, col, "Player Name")
        prevNames = Fld(rec, col, "Previous Names")
        pid = ""
        how = ""

        If uidToPID.Exists(uid) Then pid = uidToPID(uid)

        If pid <> "" Then
            how = "UID"
            nUID = nUID + 1
            r = uidToRow(uid)
            If UCase$(Trim$(SafeText(wsI.Cells(r, "C").Value))) = "NEEDS ID" Then wsI.Cells(r, "C").Value = "manual"
        Else
            pid = MatchByName(gameName, prevNames, nameToID)
            If uidToRow.Exists(uid) Then
                r = uidToRow(uid)
            Else
                idsLast = idsLast + 1
                r = idsLast
                uidToRow.Add uid, r
                uidToPID.Add uid, ""
                wsI.Cells(r, "A").Value = uid
                wsI.Cells(r, "E").Value = pullDate
                wsI.Cells(r, "E").NumberFormat = "yyyy-mm-dd"
            End If
            If pid <> "" Then
                how = "auto-name"
                nAuto = nAuto + 1
                wsI.Cells(r, "B").Value = pid
                wsI.Cells(r, "C").Value = "auto-name"
                uidToPID(uid) = pid
            Else
                how = "NEEDS ID"
                nNeed = nNeed + 1
                wsI.Cells(r, "C").Value = "NEEDS ID"
                needList = needList & vbLf & "  " & gameName
            End If
        End If
        wsI.Cells(uidToRow(uid), "D").Value = gameName

        If pid <> "" Then
            If seenPID.Exists(pid) Then
                dupList = dupList & vbLf & "  ID " & pid & ": " & seenPID(pid) & " and " & gameName
            Else
                seenPID.Add pid, gameName
            End If
        End If

        renamed = Fld(rec, col, "Renamed Since Last Run")
        If LCase$(Left$(renamed, 4)) = "was:" Then
            renameList = renameList & vbLf & "  " & Trim$(Mid$(renamed, 5)) & "  ->  " & gameName
        End If

        rankTxt = Fld(rec, col, "Rank")
        If rankTxt <> "" Then rankTxt = "R" & rankTxt

        outRow = outRow + 1
        wsR.Cells(outRow, 1).Value = pid
        If pid <> "" Then
            If idToName.Exists(pid) Then wsR.Cells(outRow, 2).Value = idToName(pid)
        End If
        wsR.Cells(outRow, 3).Value = gameName
        wsR.Cells(outRow, 4).Value = uid
        wsR.Cells(outRow, 5).Value = how
        wsR.Cells(outRow, 6).Value = renamed
        wsR.Cells(outRow, 7).Value = prevNames
        wsR.Cells(outRow, 8).Value = rankTxt
        wsR.Cells(outRow, 9).Value = ToNum(Fld(rec, col, "HQ Level"))
        wsR.Cells(outRow, 10).Value = ToNum(Fld(rec, col, "Power"))
        wsR.Cells(outRow, 11).Value = ToNum(Fld(rec, col, "Buildings Power"))
        wsR.Cells(outRow, 12).Value = ToNum(Fld(rec, col, "Science Power"))
        wsR.Cells(outRow, 13).Value = ToNum(Fld(rec, col, "Army Power"))
        wsR.Cells(outRow, 14).Value = ToNum(Fld(rec, col, "Heroes Power"))
        wsR.Cells(outRow, 15).Value = ToNum(Fld(rec, col, "Vehicle Power"))
        wsR.Cells(outRow, 16).Value = ToNum(Fld(rec, col, "Kills"))
        wsR.Cells(outRow, 17).Value = IsoToDate(Fld(rec, col, "Joined (most recent)"))
        wsR.Cells(outRow, 18).Value = pullDate
        If how = "NEEDS ID" Then
            wsR.Range(wsR.Cells(outRow, 1), wsR.Cells(outRow, 18)).Interior.Color = RGB(255, 242, 153)
        End If

        histRow = histRow + 1
        wsH.Cells(histRow, 1).Value = pullDate
        wsH.Cells(histRow, 2).Value = pid
        wsH.Cells(histRow, 3).Value = uid
        wsH.Cells(histRow, 4).Value = gameName
        wsH.Cells(histRow, 5).Value = ToNum(Fld(rec, col, "Power"))
        wsH.Cells(histRow, 6).Value = rankTxt
        wsH.Cells(histRow, 7).Value = ToNum(Fld(rec, col, "HQ Level"))
        wsH.Cells(histRow, 8).Value = ToNum(Fld(rec, col, "Army Power"))
        nRows = nRows + 1
NextRec:
    Next i

    ' ---------- squads (same folder, same date) ----------
    sqPath = Left$(f, InStrRev(f, "\")) & "GT_squads_detail_" & pullDateTxt & ".csv"
    If Dir(sqPath) <> "" Then
        sqMsg = ImportSquadsFile(sqPath, uidToPID)
    Else
        sqMsg = "Squads: no GT_squads_detail_" & pullDateTxt & ".csv next to it, so squads weren't updated."
    End If

    ' ---------- tidy ----------
    wsR.Columns("Q:R").NumberFormat = "yyyy-mm-dd"
    wsH.Columns("A").NumberFormat = "yyyy-mm-dd"
    wsR.Columns("I:P").NumberFormat = "#,##0"
    wsH.Columns("E").NumberFormat = "#,##0"
    wsH.Columns("G:H").NumberFormat = "#,##0"
    wsR.Columns("A:R").AutoFit
    wsI.Columns("A:F").AutoFit
    wsH.Columns("A:H").AutoFit

    Application.Calculation = oldCalc
    Application.ScreenUpdating = oldScreen
    Application.EnableEvents = oldEvents

    msg = "Imported " & nRows & " players (" & pullDateTxt & ")." & vbLf & vbLf & _
          "Matched by UID: " & nUID & vbLf & _
          "Matched by name (auto-name): " & nAuto & vbLf & _
          "NEEDS ID: " & nNeed
    If nNeed > 0 Then msg = msg & needList & vbLf & _
          "-> Fill their Player ID in 'Radar IDs' column B, then import again."
    If renameList <> "" Then msg = msg & vbLf & vbLf & "Real renames since last run:" & renameList
    If dupList <> "" Then msg = msg & vbLf & vbLf & "!! Same Player ID on two accounts (check Radar IDs):" & dupList
    If Len(msg) > 1000 Then msg = Left$(msg, 1000) & vbLf & "...(see the Radar sheet; NEEDS ID rows are yellow)"
    msg = msg & vbLf & vbLf & sqMsg
    MsgBox msg, IIf(nNeed > 0 Or dupList <> "", vbExclamation, vbInformation), "Radar"
    Exit Sub

ReadFail:
    MsgBox "Couldn't read that file: " & Err.Description & vbLf & _
           "If it's open in Excel, close it and try again. Nothing was changed.", vbExclamation, "Radar"
    Exit Sub

CleanFail:
    Application.Calculation = oldCalc
    Application.ScreenUpdating = oldScreen
    Application.EnableEvents = oldEvents
    MsgBox "Radar import stopped: error " & Err.Number & ": " & Err.Description & vbLf & _
           "Only the three Radar sheets could have been touched.", vbExclamation, "Radar"
End Sub

' ---------------------------------------------------------------------
' ImportRadarSquadsCSV: run this only if you want to import a squads file
' by itself. ImportRadarCSV already does it when the file is next to the
' GT_radar CSV. Needs Radar IDs (run ImportRadarCSV at least once first).
' ---------------------------------------------------------------------
Public Sub ImportRadarSquadsCSV()
    Dim f As Variant, wsI As Worksheet, uidToPID As Object, r As Long, uid As String
    Dim oldEvents As Boolean, oldScreen As Boolean, msg As String

    On Error Resume Next
    Set wsI = ThisWorkbook.Worksheets(SH_IDS)
    On Error GoTo 0
    If wsI Is Nothing Then
        MsgBox "Run ImportRadarCSV first (no 'Radar IDs' sheet yet).", vbExclamation, "Radar"
        Exit Sub
    End If

    f = Application.GetOpenFilename("CSV files (*.csv),*.csv", , "Pick the GT_squads_detail CSV to import")
    If VarType(f) = vbBoolean Then Exit Sub

    Set uidToPID = CreateObject("Scripting.Dictionary")
    For r = 2 To wsI.Cells(wsI.Rows.count, "A").End(xlUp).Row
        uid = CleanUID(SafeText(wsI.Cells(r, "A").Value))
        If uid <> "" And Not uidToPID.Exists(uid) Then uidToPID.Add uid, PidText(SafeText(wsI.Cells(r, "B").Value))
    Next r

    oldEvents = Application.EnableEvents
    oldScreen = Application.ScreenUpdating
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    On Error GoTo Fail
    msg = ImportSquadsFile(CStr(f), uidToPID)
    Application.ScreenUpdating = oldScreen
    Application.EnableEvents = oldEvents
    MsgBox msg, vbInformation, "Radar"
    Exit Sub
Fail:
    Application.ScreenUpdating = oldScreen
    Application.EnableEvents = oldEvents
    MsgBox "Squads import stopped: error " & Err.Number & ": " & Err.Description, vbExclamation, "Radar"
End Sub

' Reads a GT_squads_detail CSV into the Radar Squads sheet (replacing it).
' Returns a one-line summary. Player ID comes from Radar IDs by UID.
Private Function ImportSquadsFile(ByVal path As String, uidToPID As Object) As String
    Dim csvRows As Collection, hdr As Variant, rec As Variant, col As Object
    Dim ws As Worksheet, i As Long, outRow As Long, lastRow As Long
    Dim uid As String, pid As String, sqNum As String, nPlayers As Object, nNoID As Long

    Set csvRows = ParseCsv(ReadUtf8(path))
    If csvRows.count < 2 Then
        ImportSquadsFile = "Squads: the squads file had no data rows, so squads weren't updated."
        Exit Function
    End If
    hdr = csvRows(1)
    Set col = CreateObject("Scripting.Dictionary")
    col.CompareMode = vbTextCompare
    For i = LBound(hdr) To UBound(hdr)
        col(Trim$(CStr(hdr(i)))) = i
    Next i
    If Not (col.Exists("UID") And col.Exists("Troop Types")) Then
        ImportSquadsFile = "Squads: that file isn't a GT_squads_detail CSV, so squads weren't updated."
        Exit Function
    End If

    Set ws = GetOrMakeSheet(SH_SQ)
    lastRow = ws.Cells(ws.Rows.count, "C").End(xlUp).Row
    If lastRow >= 2 Then ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, 9)).ClearContents
    ws.Range("A1:I1").Value = Array("Date", "Player ID", "UID", "Game Name", "Squad #", _
                                    "Power", "Troop Types", "Heroes", "Seen At")
    ws.Rows(1).Font.Bold = True
    ws.Columns("B:C").NumberFormat = "@"

    Set nPlayers = CreateObject("Scripting.Dictionary")
    outRow = 1
    For i = 2 To csvRows.count
        rec = csvRows(i)
        uid = CleanUID(Fld(rec, col, "UID"))
        If uid = "" Then GoTo NextSq
        pid = ""
        If uidToPID.Exists(uid) Then pid = uidToPID(uid)
        sqNum = Fld(rec, col, "Squad # (1 = strongest)")
        If sqNum = "" Then sqNum = Fld(rec, col, "Squad #")

        outRow = outRow + 1
        ws.Cells(outRow, 1).Value = IsoToDate(Fld(rec, col, "Date"))
        ws.Cells(outRow, 2).Value = pid
        ws.Cells(outRow, 3).Value = uid
        ws.Cells(outRow, 4).Value = Fld(rec, col, "Player Name")
        ws.Cells(outRow, 5).Value = ToNum(sqNum)
        ws.Cells(outRow, 6).Value = ToNum(Fld(rec, col, "Power"))
        ws.Cells(outRow, 7).Value = Fld(rec, col, "Troop Types")
        ws.Cells(outRow, 8).Value = Fld(rec, col, "Heroes")
        ws.Cells(outRow, 9).Value = Fld(rec, col, "Seen At")
        If Not nPlayers.Exists(uid) Then
            nPlayers.Add uid, True
            If pid = "" Then nNoID = nNoID + 1
        End If
NextSq:
    Next i

    ws.Columns("A").NumberFormat = "yyyy-mm-dd"
    ws.Columns("F").NumberFormat = "#,##0"
    ws.Columns("A:F").AutoFit
    ws.Columns("I").AutoFit

    ImportSquadsFile = "Squads: " & (outRow - 1) & " squads for " & nPlayers.count & " players imported."
    If nNoID > 0 Then ImportSquadsFile = ImportSquadsFile & " " & nNoID & _
        " of those players have no Player ID yet (fill Radar IDs, then import again)."
End Function

' ---------------------------------------------------------------------
' Roster lookups (same block layout the Player Tracking macro uses):
'   R5/R4: ID A, Name B, AKA D | R3: E/F/H | R2: I/J/L | R1: M/N/P, from row 3
' idToName: Player ID -> roster name
' nameToID: name key (roster name or any AKA) -> Player ID, or AMBIG
' ---------------------------------------------------------------------
Private Sub BuildRosterMaps(ws As Worksheet, ByRef idToName As Object, ByRef nameToID As Object)
    Dim blocks As Variant, i As Long, r As Long, j As Long
    Dim pid As String, nm As String, aka As String, parts As Variant

    Set idToName = CreateObject("Scripting.Dictionary")
    Set nameToID = CreateObject("Scripting.Dictionary")
    blocks = Array(Array("A", "B", "D"), Array("E", "F", "H"), Array("I", "J", "L"), Array("M", "N", "P"))

    For i = LBound(blocks) To UBound(blocks)
        r = 3
        Do
            pid = PidText(SafeText(ws.Cells(r, blocks(i)(0)).Value))
            nm = Trim$(SafeText(ws.Cells(r, blocks(i)(1)).Value))
            aka = SafeText(ws.Cells(r, blocks(i)(2)).Value)
            If pid = "" And nm = "" And Trim$(aka) = "" Then Exit Do
            If pid <> "" Then
                If Not idToName.Exists(pid) Then idToName.Add pid, nm
                AddKey nameToID, NameKey(nm), pid
                aka = Replace(Replace(Replace(aka, vbCrLf, ","), vbCr, ","), vbLf, ",")
                aka = Replace(Replace(Replace(aka, ";", ","), "/", ","), "|", ",")
                parts = Split(aka, ",")
                For j = LBound(parts) To UBound(parts)
                    AddKey nameToID, NameKey(CStr(parts(j))), pid
                Next j
            End If
            r = r + 1
        Loop
    Next i
End Sub

Private Sub AddKey(d As Object, ByVal k As String, ByVal pid As String)
    If k = "" Or pid = "" Then Exit Sub
    If Not d.Exists(k) Then
        d.Add k, pid
    ElseIf CStr(d(k)) <> pid Then
        d(k) = AMBIG
    End If
End Sub

' Game name + previous names -> one Player ID, or "" if none or more than one.
Private Function MatchByName(ByVal gameName As String, ByVal prevNames As String, nameToID As Object) As String
    Dim cands As Variant, i As Long, k As String, v As String, found As String

    cands = Split(gameName & ";" & prevNames, ";")
    For i = LBound(cands) To UBound(cands)
        k = NameKey(CStr(cands(i)))
        If k <> "" Then
            If nameToID.Exists(k) Then
                v = CStr(nameToID(k))
                If v = AMBIG Then Exit Function          ' ambiguous: don't guess
                If found = "" Then
                    found = v
                ElseIf found <> v Then
                    Exit Function                        ' names point to two IDs: don't guess
                End If
            End If
        End If
    Next i
    MatchByName = found
End Function

' ---------------------------------------------------------------------
' NameKey: name with decorations stripped. Keeps A-Z, 0-9 (case ignored),
' common accented/look-alike letters as their plain letter, and CJK /
' kana / Hangul as-is. Drops dots, bullets, dashes, spaces, degree signs,
' bear-face symbols, the U+4E97 decoration character, and emoji.
' ---------------------------------------------------------------------
Private Function NameKey(ByVal s As String) As String
    Dim i As Long, code As Long, ch As String, b As String, out As String

    For i = 1 To Len(s)
        code = AscW(Mid$(s, i, 1)) And &HFFFF&
        If code >= &HFF01& And code <= &HFF5E& Then code = code - &HFEE0&   ' fullwidth -> normal
        Select Case code
            Case 48 To 57, 65 To 90
                out = out & ChrW(code)
            Case 97 To 122
                out = out & ChrW(code - 32)
            Case Else
                b = BaseLetter(code)
                If b <> "" Then
                    out = out & b
                ElseIf code >= &H2E80& And Not IsDecor(code) Then
                    out = out & ChrW(code)
                End If
        End Select
    Next i
    NameKey = out
End Function

Private Function IsDecor(ByVal code As Long) As Boolean
    Select Case code
        Case &H4E97&                          ' U+4E97 decoration character
            IsDecor = True
        Case &H3000& To &H303F&               ' CJK punctuation, ideographic space
            IsDecor = True
        Case &HD800& To &HF8FF&               ' emoji halves, private use
            IsDecor = True
        Case &HFB50& To &HFDFF&, &HFE00& To &HFE0F&, &HFE70& To &HFEFF&   ' Arabic presentation forms used in bear faces
            IsDecor = True
        Case &HFF00& To &HFF60&, &HFFE0& To &HFFFF&
            IsDecor = True
    End Select
End Function

Private Function BaseLetter(ByVal code As Long) As String
    Select Case code
        Case &HC0& To &HC5&, &HE0& To &HE5&, &H410&, &H430&: BaseLetter = "A"
        Case &H412&: BaseLetter = "B"
        Case &HC7&, &HE7&, &H421&, &H441&: BaseLetter = "C"
        Case &HC8& To &HCB&, &HE8& To &HEB&, &H116& To &H11B&, &H415&, &H435&: BaseLetter = "E"
        Case &HCC& To &HCF&, &HEC& To &HEF&: BaseLetter = "I"
        Case &H41A&: BaseLetter = "K"
        Case &H41C&: BaseLetter = "M"
        Case &HD1&, &HF1&, &H14A&, &H14B&, &H41D&: BaseLetter = "N"
        Case &HD2& To &HD6&, &HD8&, &HF2& To &HF6&, &HF8&, &H1ECC&, &H1ECD&, &H41E&, &H43E&: BaseLetter = "O"
        Case &H420&, &H440&: BaseLetter = "P"
        Case &H422&: BaseLetter = "T"
        Case &HD9& To &HDC&, &HF9& To &HFC&: BaseLetter = "U"
        Case &H425&, &H445&: BaseLetter = "X"
        Case &HDD&, &HFD&, &HFF&, &H443&: BaseLetter = "Y"
        Case &HDF&: BaseLetter = "SS"
    End Select
End Function

' ---------------------------------------------------------------------
' Small helpers
' ---------------------------------------------------------------------
Private Function GetOrMakeSheet(ByVal nm As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nm)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count))
        ws.Name = nm
    End If
    Set GetOrMakeSheet = ws
End Function

Private Function Fld(rec As Variant, col As Object, ByVal nm As String) As String
    Dim idx As Long
    If Not col.Exists(nm) Then Exit Function
    idx = col(nm)
    If idx > UBound(rec) Then Exit Function
    Fld = Trim$(CStr(rec(idx)))
End Function

Private Function SafeText(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    SafeText = CStr(v)
End Function

' ="1185933489000177" (Excel text trick in the CSV) -> 1185933489000177
Private Function CleanUID(ByVal s As String) As String
    s = Replace(s, "=", "")
    s = Replace(s, """", "")
    CleanUID = Trim$(s)
End Function

Private Function PidText(ByVal s As String) As String
    s = Replace(s, Chr(160), "")
    s = Replace(s, " ", "")
    PidText = UCase$(Trim$(s))
End Function

Private Function ToNum(ByVal s As String) As Variant
    If s = "" Then
        ToNum = Empty
    ElseIf IsNumeric(s) Then
        ToNum = CDbl(s)
    Else
        ToNum = s
    End If
End Function

Private Function IsoToDate(ByVal s As String) As Variant
    s = Trim$(s)
    If Len(s) >= 10 Then
        If Mid$(s, 5, 1) = "-" And Mid$(s, 8, 1) = "-" Then
            If IsNumeric(Left$(s, 4)) And IsNumeric(Mid$(s, 6, 2)) And IsNumeric(Mid$(s, 9, 2)) Then
                IsoToDate = DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 6, 2)), CInt(Mid$(s, 9, 2)))
                Exit Function
            End If
        End If
    End If
    IsoToDate = Empty
End Function

' Reads the CSV as UTF-8 so Chinese/Korean/decorated names survive.
Private Function ReadUtf8(ByVal path As String) As String
    Dim stm As Object, s As String
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2                 ' text
    stm.Charset = "utf-8"
    stm.Open
    stm.LoadFromFile path
    s = stm.ReadText(-1)
    stm.Close
    If Len(s) > 0 Then
        If Left$(s, 1) = ChrW(&HFEFF) Then s = Mid$(s, 2)
    End If
    ReadUtf8 = s
End Function

' Splits CSV text into rows (each a 0-based array of fields). Handles
' quoted fields, doubled quotes and commas inside names.
Private Function ParseCsv(ByVal s As String) As Collection
    Dim out As Collection, fields As Collection
    Dim i As Long, n As Long, ch As String, cur As String, inQ As Boolean

    Set out = New Collection
    Set fields = New Collection
    n = Len(s)
    i = 1
    Do While i <= n
        ch = Mid$(s, i, 1)
        If inQ Then
            If ch = """" Then
                If Mid$(s, i + 1, 1) = """" Then
                    cur = cur & """"
                    i = i + 1
                Else
                    inQ = False
                End If
            Else
                cur = cur & ch
            End If
        Else
            Select Case ch
                Case """"
                    inQ = True
                Case ","
                    fields.Add cur
                    cur = ""
                Case vbCr
                    ' ignore
                Case vbLf
                    fields.Add cur
                    cur = ""
                    AddRow out, fields
                    Set fields = New Collection
                Case Else
                    cur = cur & ch
            End Select
        End If
        i = i + 1
    Loop
    If cur <> "" Or fields.count > 0 Then
        fields.Add cur
        AddRow out, fields
    End If
    Set ParseCsv = out
End Function

Private Sub AddRow(out As Collection, fields As Collection)
    Dim arr() As Variant, k As Long, blank As Boolean
    ReDim arr(0 To fields.count - 1)
    blank = True
    For k = 1 To fields.count
        arr(k - 1) = fields(k)
        If Trim$(CStr(fields(k))) <> "" Then blank = False
    Next k
    If Not blank Then out.Add arr
End Sub
