' Add plants to vendors (XK02, Purchasing data > plant-specific data), built from a recording.
' Excel (first sheet, row 1 = header), one plant per row:
'   A = Vendor # | B = Company code | C = Purchasing org | D = Plant
' (columns are found by their header names when they exist: "Vendor #", "Company Code", "Purchasing Org", "Plant";
' otherwise columns A-D in that order are used)
' For each row: XK02 > only the Purchasing data view > plant-specific data > adds the plant > Save.
' SAP GUI must be open and logged in (language EN). It uses your first SAP window, so leave SAP alone while it runs.
' Results: logs\plants-results-<date-time>.csv (open in Excel), logs\plants-results-history.csv and add-plants-log.txt.
Option Explicit

' ===== Settings =====
Dim LOG_FOLDER
Dim EXISTS_WORDS
Dim VENDOR_FILE, TCODE, DEFAULT_CC, DRY_RUN, CHECK_ONLY, START_ROW, MAX_VENDORS, MAX_FAILS_IN_ROW, WAIT_SECS, SKIP_DONE
VENDOR_FILE = "Add Plants.xlsx"   ' Excel list: searched in the "lists" folder, then next to the script; or give a full path
TCODE = "XK02"            ' transaction used to add the plants
LOG_FOLDER = "logs"       ' folder for the log, the results and the done list (relative to the base folder; created when missing)
DEFAULT_CC = ""           ' company code used when the Company code cell is blank ("" = leave the field as SAP has it)
DRY_RUN = False           ' True = look only: opens each vendor up to the plant popup, then leaves WITHOUT adding anything
CHECK_ONLY = False        ' True = only run the start-up check (SAP, Excel) and show a report; touches nothing in SAP
START_ROW = 2             ' first Excel row to process (row 1 is the header)
MAX_VENDORS = 0           ' 0 = every row in the Excel file; use 1 to test with a single row
MAX_FAILS_IN_ROW = 3      ' stop after this many failures in a row
SKIP_DONE = True          ' skip a row already completed TODAY (same vendor, company code, purchasing org and plant); a new day runs again
WAIT_SECS = 120           ' how long to wait for slow SAP screens
EXISTS_WORDS = "exist,already,duplicate"   ' a SAP message with one of these words means "the plant is already there": the popups are closed (X) and the script goes on to the next row
' ====================

VENDOR_FILE = FindListFile(VENDOR_FILE)

Function CleanPath(p)
  p = Trim(Replace(p, Chr(34), ""))
  Do While Right(p, 1) = "\"
    p = Left(p, Len(p) - 1)
  Loop
  CleanPath = p
End Function

Function ScriptDir()
  ScriptDir = CreateObject("Scripting.FileSystemObject").GetParentFolderName(WScript.ScriptFullName)
End Function

' ---- folder layout: scripts\ lists\ attachments\ logs\ (the old "everything in one folder" layout still works) ----
Function FsoGet()
  Set FsoGet = CreateObject("Scripting.FileSystemObject")
End Function

Function IsAbsolutePath(p)
  IsAbsolutePath = (InStr(p, ":") > 0 Or Left(p, 2) = "\\")
End Function

' base folder: the parent of the folder this script is in when that folder is called "scripts", else the script folder itself
Function BaseDir()
  Dim sd
  sd = ScriptDir()
  If LCase(Mid(sd, InStrRev(sd, "\") + 1)) = "scripts" Then
    BaseDir = FsoGet().GetParentFolderName(sd)
  Else
    BaseDir = sd
  End If
End Function

' the vendor list: a full path is used as it is; otherwise it is searched in <base>\lists, <base> and the script folder
Function FindListFile(p)
  Dim f, c, i
  p = CleanPath(p)
  If IsAbsolutePath(p) Then
    FindListFile = p
    Exit Function
  End If
  Set f = FsoGet()
  c = Array(BaseDir() & "\lists\" & p, BaseDir() & "\" & p, ScriptDir() & "\" & p)
  For i = 0 To UBound(c)
    If f.FileExists(c(i)) Then
      FindListFile = c(i)
      Exit Function
    End If
  Next
  ' not found under that name: when there is exactly ONE Excel file in lists\ / the base folder / the script folder, use it
  Dim all, one
  all = XlsxFiles()
  one = Split(all, "|")
  If all <> "" And UBound(one) = 0 Then
    FindListFile = one(0)
    Exit Function
  End If
  FindListFile = c(0)
End Function

' full paths of the .xlsx files (not Excel's ~$ temp files) in lists\, the base folder and the script folder, separated by |
Function XlsxFiles()
  Dim f, dirs, i, fl, file, res, seen
  Set f = FsoGet()
  Set seen = CreateObject("Scripting.Dictionary")
  dirs = Array(BaseDir() & "\lists", BaseDir(), ScriptDir())
  res = ""
  For i = 0 To UBound(dirs)
    If f.FolderExists(dirs(i)) Then
      For Each file In f.GetFolder(dirs(i)).Files
        If LCase(f.GetExtensionName(file.Name)) = "xlsx" And Left(file.Name, 2) <> "~$" Then
          If Not seen.Exists(LCase(file.Path)) Then
            seen(LCase(file.Path)) = True
            If res <> "" Then res = res & "|"
            res = res & file.Path
          End If
        End If
      Next
    End If
  Next
  XlsxFiles = res
End Function

' folder for the log and the done list (created when missing; falls back to the script folder)
Function ResolveLogDir(p)
  Dim d, f
  p = CleanPath(p)
  Set f = FsoGet()
  If p = "" Then
    ResolveLogDir = ScriptDir()
    Exit Function
  End If
  If IsAbsolutePath(p) Then
    d = p
  Else
    d = BaseDir() & "\" & p
  End If
  On Error Resume Next
  If Not f.FolderExists(d) Then f.CreateFolder d
  If Err.Number <> 0 Then Err.Clear
  On Error GoTo 0
  If f.FolderExists(d) Then
    ResolveLogDir = d
  Else
    ResolveLogDir = ScriptDir()
  End If
End Function

Const LIFNR_ID = "wnd[0]/usr/ctxtRF02K-LIFNR"
Const PURCH_CHECK = "wnd[0]/usr/chkRF02K-D0310"   ' view "Purchasing data"
Const PLANT_POPUP_CHK = "wnd[1]/usr/chkWRF02K-HINZE"
Const PLANT_TABLE = "wnd[1]/usr/tblSAPMF02KTCTRL_ABWEICHUNGEN/ctxtWRF02K-WERKS[0,0]"

Dim fso, session, application, connection, SapGuiAuto, logPath, doneFile, gErr, runLabel, gSapInfo, logDir, resultsFile, historyFile, resultLines, gStuck, gAlready
Set fso = CreateObject("Scripting.FileSystemObject")
logDir = ResolveLogDir(LOG_FOLDER)
logPath = fso.BuildPath(logDir, "add-plants-log.txt")
doneFile = fso.BuildPath(logDir, "add-plants-done.txt")
gErr = ""
gStuck = False
gAlready = False

Sub Log(msg)
  Dim f
  Set f = fso.OpenTextFile(logPath, 8, True)
  f.WriteLine Now & "  " & msg
  f.Close
End Sub

' Trace lines carry the seconds since the vendor started (+total) and since the previous trace line (+step), to find slow steps
Dim gT0, gTLast
gT0 = Timer: gTLast = Timer
Function Elapsed(since)
  Dim d
  d = Timer - since
  If d < 0 Then d = d + 86400
  Elapsed = Int(d * 10) / 10
End Function

Sub Trace(m)
  Dim stamp
  stamp = "[+" & Elapsed(gT0) & " s total, +" & Elapsed(gTLast) & " s step]"
  gTLast = Timer
  Log "      " & stamp & " " & m
End Sub

Function Find(id)
  Dim o
  Set o = Nothing
  On Error Resume Next
  Set o = session.findById(id, False)
  If Err.Number <> 0 Then
    Err.Clear
    Set o = Nothing
  End If
  On Error GoTo 0
  Set Find = o
End Function

Function WaitFor(id, seconds)
  Dim i, o
  Set o = Nothing
  For i = 1 To seconds * 2
    Set o = Find(id)
    If Not o Is Nothing Then Exit For
    WScript.Sleep 500
  Next
  Set WaitFor = o
End Function

Function Press(id)
  Press = False
  On Error Resume Next
  session.findById(id).press
  If Err.Number <> 0 Then
    gErr = "press " & id & ": " & Err.Description
    Err.Clear
  Else
    Press = True
  End If
  On Error GoTo 0
End Function

Function SetText(id, value)
  SetText = False
  On Error Resume Next
  session.findById(id).text = value
  If Err.Number <> 0 Then
    gErr = "set text " & id & ": " & Err.Description
    Err.Clear
  Else
    SetText = True
  End If
  On Error GoTo 0
End Function

Function SetChecked(id, value)
  SetChecked = False
  On Error Resume Next
  session.findById(id).selected = value
  If Err.Number <> 0 Then
    gErr = "tick " & id & ": " & Err.Description
    Err.Clear
  Else
    SetChecked = True
  End If
  On Error GoTo 0
End Function

Function SendKey(id, key)
  SendKey = False
  On Error Resume Next
  session.findById(id).sendVKey key
  If Err.Number <> 0 Then
    gErr = "key " & key & " on " & id & ": " & Err.Description
    Err.Clear
  Else
    SendKey = True
  End If
  On Error GoTo 0
End Function

Function StatusText()
  Dim sb
  StatusText = ""
  On Error Resume Next
  Set sb = session.findById("wnd[0]/sbar")
  If Err.Number = 0 Then StatusText = sb.text
  Err.Clear
  On Error GoTo 0
End Function

Function StatusError()
  Dim sb
  StatusError = ""
  On Error Resume Next
  Set sb = session.findById("wnd[0]/sbar")
  If Err.Number = 0 Then
    If sb.messageType = "E" Then StatusError = sb.text
  End If
  Err.Clear
  On Error GoTo 0
End Function

Function PopupTitle(n)
  Dim w
  PopupTitle = ""
  Set w = Find("wnd[" & n & "]")
  If Not w Is Nothing Then
    On Error Resume Next
    PopupTitle = w.text
    Err.Clear
    On Error GoTo 0
  End If
End Function

Function TitleText()
  TitleText = ""
  On Error Resume Next
  TitleText = session.findById("wnd[0]").text
  If Err.Number <> 0 Then
    Err.Clear
    TitleText = session.findById("wnd[0]/titl").text
  End If
  Err.Clear
  On Error GoTo 0
End Function

Function ScreenNo()
  ScreenNo = ""
  On Error Resume Next
  ScreenNo = session.info.screenNumber
  Err.Clear
  On Error GoTo 0
End Function

' Closes one popup SAFELY. It never confirms a question with "Yes" / Enter, so it cannot log you off or save.
Function ClosePopup(n)
  Dim title
  ClosePopup = False
  If Find("wnd[" & n & "]") Is Nothing Then Exit Function
  title = PopupTitle(n)
  If InStr(LCase(title), "attachment list") > 0 And Not Find("wnd[" & n & "]/tbar[0]/btn[0]") Is Nothing Then
    Press "wnd[" & n & "]/tbar[0]/btn[0]"
  ElseIf Not Find("wnd[" & n & "]/usr/btnSPOP-OPTION2") Is Nothing Then
    Press "wnd[" & n & "]/usr/btnSPOP-OPTION2"
  Else
    On Error Resume Next
    session.findById("wnd[" & n & "]").Close
    Err.Clear
    On Error GoTo 0
  End If
  Trace "closed popup: " & title
  WScript.Sleep 700
  ClosePopup = True
End Function

' close popups left over from a previous step (innermost first)
Sub ClosePopups()
  Dim i
  For i = 4 To 1 Step -1
    ClosePopup i
  Next
End Sub

' lists the Excel files that were found, to help when the name does not match
Function XlsxHint()
  Dim all
  all = XlsxFiles()
  If all = "" Then
    XlsxHint = vbCrLf & "  (no .xlsx file was found in the lists folder, the base folder or the script folder)"
  Else
    XlsxHint = vbCrLf & "  Excel files found: " & Replace(all, "|", vbCrLf & "    ")
  End If
End Function

' ---- start-up check: tells the user in plain words what to fix before anything touches SAP ----
Function Preflight()
  Dim problems, xl, tf, usr, lng, sysName, clientNo, cnt, wtxt, bad
  problems = ""
  gSapInfo = ""

  ' 1. the script folder must be writable (log and done list are written next to the script)
  On Error Resume Next
  Set tf = fso.OpenTextFile(logPath, 8, True)
  If Err.Number <> 0 Then
    problems = problems & vbCrLf & "- The folder of this script is read-only. Unzip the files into a normal folder (for example C:\SAP-scripts) and run the script from there. (Log folder: " & logDir & ")"
    Err.Clear
  Else
    tf.Close
  End If

  ' 2. Excel is needed to read the vendor list
  Set xl = Nothing
  Set xl = CreateObject("Excel.Application")
  If Err.Number <> 0 Then
    problems = problems & vbCrLf & "- Excel is not available on this PC (the script reads the vendor list through Excel)."
    Err.Clear
  Else
    xl.Quit
  End If
  Set xl = Nothing
  On Error GoTo 0

  ' 3. the vendor list
  If Not fso.FileExists(VENDOR_FILE) Then
    problems = problems & vbCrLf & "- The vendor Excel file was not found: " & VENDOR_FILE & vbCrLf & "  Put it in the ""lists"" folder (or next to the script) with that name, or change VENDOR_FILE at the top of the script." & XlsxHint()
  End If

  ' 4. SAP GUI, scripting, logon, language
  On Error Resume Next
  Set SapGuiAuto = Nothing
  Set SapGuiAuto = GetObject("SAPGUI")
  If Err.Number <> 0 Or SapGuiAuto Is Nothing Then
    Err.Clear
    problems = problems & vbCrLf & "- SAP GUI is not running. Open SAP Logon, log on, then start the script."
  Else
    Set application = Nothing
    Set application = SapGuiAuto.GetScriptingEngine
    bad = False
    If Err.Number <> 0 Then
      bad = True
      Err.Clear
    End If
    If application Is Nothing Then bad = True
    If bad Then
      problems = problems & vbCrLf & "- SAP GUI scripting is switched off on this PC. In SAP press Alt+F12, choose Options > Accessibility & Scripting > Scripting, tick 'Enable scripting' and untick the two 'Notify when...' boxes. If the option is greyed out, ask IT."
    Else
      cnt = 0
      cnt = application.Children.Count
      Err.Clear
      If cnt = 0 Then
        problems = problems & vbCrLf & "- No SAP system is open. Log on to SAP first."
      Else
        ' look at every connection and session, prefer one that is logged on
        Dim ci, si, nConn, nSess, cand, firstSess, sessErr
        Set session = Nothing
        Set firstSess = Nothing
        nConn = application.Children.Count
        nSess = 0
        For ci = 0 To nConn - 1
          Set connection = Nothing
          Set connection = application.Children(CLng(ci))
          If Err.Number = 0 Then
            cnt = 0
            cnt = connection.Children.Count
            For si = 0 To cnt - 1
              Set cand = Nothing
              Set cand = connection.Children(CLng(si))
              If Err.Number = 0 Then
                nSess = nSess + 1
                If firstSess Is Nothing Then Set firstSess = cand
                If session Is Nothing Then
                  If cand.info.user <> "" Then Set session = cand
                End If
              End If
              Err.Clear
            Next
          End If
          Err.Clear
        Next
        If session Is Nothing Then Set session = firstSess
        If session Is Nothing Then
          ' fallback: whatever SAP says is the active session
          Set cand = Nothing
          Set cand = application.ActiveSession
          If Err.Number = 0 Then
            If Not cand Is Nothing Then
              Set session = cand
              nSess = nSess + 1
            End If
          Else
            sessErr = Err.Number & " " & Err.Description
          End If
          Err.Clear
        End If
        cnt = nSess
        Err.Clear
        If cnt = 0 Then
          problems = problems & vbCrLf & "- No SAP session is open (SAP sees " & nConn & " connection(s) and 0 sessions; ActiveSession: " & sessErr & "). Log on to SAP first and wait until the SAP Easy Access screen shows. If you are already logged on, close the SAP window, open SAP Logon again and log on again (a stale connection is the usual cause). If SAP is open and logged on and you still get this, scripting is probably blocked for your SAP user on the server: ask SAP security to give your user the authorization S_SCR (activity 16, scripting) or to allow scripting on the system."
        Else
          wtxt = ""
          wtxt = session.findById("wnd[0]").Text
          If Err.Number <> 0 Then
            Err.Clear
            problems = problems & vbCrLf & "- SAP does not accept scripts (scripting may be disabled for your user on the SAP server). Ask your SAP administrator."
          Else
            usr = ""
            usr = session.info.user
            lng = ""
            lng = UCase(session.info.language)
            sysName = session.info.systemName
            clientNo = session.info.client
            Err.Clear
            If usr = "" Then
              problems = problems & vbCrLf & "- You are not logged on in SAP (the logon screen is open). Log on first."
            ElseIf lng <> "EN" Then
              problems = problems & vbCrLf & "- SAP is logged on in language " & lng & ". The script recognises English screens only. Log off and log on again with language EN."
            Else
              gSapInfo = "SAP user " & usr & ", system " & sysName & " client " & clientNo & ", language " & lng
            End If
          End If
        End If
      End If
    End If
  End If
  On Error GoTo 0
  Preflight = problems
End Function

' how many copies of this script are running right now (including this one)
Function InstancesRunning()
  Dim wmi, procs, p, n
  n = 0
  On Error Resume Next
  Set wmi = GetObject("winmgmts:\\.\root\cimv2")
  Set procs = wmi.ExecQuery("Select CommandLine from Win32_Process Where Name = 'wscript.exe' Or Name = 'cscript.exe'")
  If Err.Number = 0 Then
    For Each p In procs
      If Not IsNull(p.CommandLine) Then
        If InStr(LCase(p.CommandLine), LCase(WScript.ScriptName)) > 0 Then n = n + 1
      End If
    Next
  End If
  Err.Clear
  On Error GoTo 0
  InstancesRunning = n
End Function

Function TodayStamp()
  TodayStamp = Year(Date) & "-" & Right("0" & Month(Date), 2) & "-" & Right("0" & Day(Date), 2)
End Function

Function IsVendorNumber(s)
  Dim re
  Set re = CreateObject("VBScript.RegExp")
  re.Pattern = "^[0-9]{1,10}$"
  IsVendorNumber = re.Test(s)
End Function

Function IsTicked(id)
  Dim o
  IsTicked = False
  Set o = Find(id)
  If o Is Nothing Then Exit Function
  On Error Resume Next
  IsTicked = (o.selected = True)
  Err.Clear
  On Error GoTo 0
End Function

Function StatusType()
  Dim sb
  StatusType = ""
  On Error Resume Next
  Set sb = session.findById("wnd[0]/sbar")
  If Err.Number = 0 Then StatusType = sb.messageType
  Err.Clear
  On Error GoTo 0
End Function

Function IIfCC(cc)
  If cc = "" Then
    IIfCC = ""
  Else
    IIfCC = " (CC " & cc & ")"
  End If
End Function

Function Pad(v, n)
  Dim t
  t = CStr(v)
  If Len(t) >= n Then
    Pad = Left(t, n - 1) & " "
  Else
    Pad = t & Space(n - Len(t))
  End If
End Function

Function Q(v)
  Q = Chr(34) & Replace(CStr(v), Chr(34), Chr(34) & Chr(34)) & Chr(34)
End Function

Sub WriteCsvLine(path, line)
  Dim f
  On Error Resume Next
  Set f = fso.OpenTextFile(path, 8, True, -1)
  If Err.Number = 0 Then
    f.WriteLine line
    f.Close
  Else
    Err.Clear
  End If
  On Error GoTo 0
End Sub

' text of the labels/fields inside a popup (to put SAP's own wording in the log)
Function PopupMessage(n)
  Dim u, i, c, s, t
  PopupMessage = ""
  s = ""
  On Error Resume Next
  Set u = session.findById("wnd[" & n & "]/usr")
  If Err.Number <> 0 Then
    Err.Clear
    On Error GoTo 0
    Exit Function
  End If
  For i = 0 To u.Children.Count - 1
    Set c = u.Children(CLng(i))
    t = ""
    t = Trim(c.Text)
    If Err.Number <> 0 Then
      Err.Clear
      t = ""
    End If
    If t <> "" And Len(s) < 300 Then s = s & t & " "
  Next
  Err.Clear
  On Error GoTo 0
  PopupMessage = Trim(s)
End Function

' does this SAP text mean "the plant already exists"?
Function LooksLikeExists(txt)
  Dim w, i
  LooksLikeExists = False
  w = Split(LCase(EXISTS_WORDS), ",")
  For i = 0 To UBound(w)
    If Trim(w(i)) <> "" Then
      If InStr(LCase(txt), Trim(w(i))) > 0 Then LooksLikeExists = True
    End If
  Next
End Function

' a question we must never answer "Yes" to
Function LooksRisky(txt)
  Dim t
  t = LCase(txt)
  LooksRisky = (InStr(t, "log off") > 0 Or InStr(t, "logoff") > 0 Or InStr(t, "exit") > 0 Or InStr(t, "delete") > 0 Or InStr(t, "discard") > 0 Or InStr(t, "lost") > 0 Or InStr(t, "cancel") > 0)
End Function

' the plant already exists: close the popups with X (nothing is saved) and report it
Function MarkExists(txt, plant, ByRef msg)
  ClosePopups
  gAlready = True
  msg = "plant " & plant & " already exists for this vendor / purchasing org (SAP: " & txt & ")"
  MarkExists = True
End Function

' waits for the plant popup. SAP may first ask a question (the recording pressed its first button, "Yes").
Function WaitPlantPopup(seconds, ByRef why)
  Dim t0, txt, answered
  WaitPlantPopup = False
  why = ""
  answered = False
  t0 = Timer
  Do While Timer - t0 < seconds
    If Not Find(PLANT_POPUP_CHK) Is Nothing Then
      WaitPlantPopup = True
      Exit Function
    End If
    If Not Find("wnd[1]") Is Nothing Then
      txt = PopupTitle(1) & " - " & PopupMessage(1)
      If Not Find("wnd[1]/usr/btnSPOP-OPTION1") Is Nothing And Not answered And Not LooksRisky(txt) Then
        Trace "SAP asks: " & txt & "  (pressing the first button, as in the recording)"
        answered = True
        Press "wnd[1]/usr/btnSPOP-OPTION1"
        WaitIdle 20
      Else
        why = "unexpected popup: " & txt
        Exit Function
      End If
    End If
    WScript.Sleep 400
  Loop
  why = "the plant popup did not appear within " & seconds & " s (window title: " & TitleText() & ", status bar: " & StatusText() & ")"
End Function

' writes the buttons of the application toolbar (id, text, tooltip) to the log, to see what is on the screen
Sub DumpAppToolbar()
  Dim bar, i, n, b
  On Error Resume Next
  Set bar = session.findById("wnd[0]/tbar[1]")
  n = bar.Children.Count
  If Err.Number <> 0 Then
    Trace "could not read the application toolbar: " & Err.Description
    Err.Clear
    On Error GoTo 0
    Exit Sub
  End If
  For i = 0 To n - 1
    Set b = bar.Children(CLng(i))
    Trace "   toolbar button: " & b.Id & "  text=[" & b.Text & "]  tooltip=[" & b.Tooltip & "]"
    Err.Clear
  Next
  Err.Clear
  On Error GoTo 0
End Sub

' presses the application toolbar button whose text or tooltip contains "what" (True when pressed)
Function PressByText(what)
  Dim bar, i, n, b, t
  PressByText = False
  On Error Resume Next
  Set bar = session.findById("wnd[0]/tbar[1]")
  n = bar.Children.Count
  If Err.Number <> 0 Then
    Err.Clear
    On Error GoTo 0
    Exit Function
  End If
  For i = 0 To n - 1
    Set b = bar.Children(CLng(i))
    t = LCase(b.Text & " " & b.Tooltip)
    If Err.Number <> 0 Then
      Err.Clear
      t = ""
    End If
    If InStr(t, LCase(what)) > 0 Then
      b.press
      If Err.Number = 0 Then PressByText = True
      Err.Clear
      Exit For
    End If
  Next
  Err.Clear
  On Error GoTo 0
End Function

' waits until SAP is no longer busy (bounded)
Sub WaitIdle(seconds)
  Dim t0, b
  t0 = Timer
  On Error Resume Next
  Do While Timer - t0 < seconds
    b = False
    b = session.Busy
    If Err.Number <> 0 Then
      Err.Clear
      Exit Do
    End If
    If Not b Then Exit Do
    WScript.Sleep 300
  Loop
  Err.Clear
  On Error GoTo 0
  WScript.Sleep 400
End Sub

' waits until the screen number differs from "before" (bounded); returns True when it changed
Function WaitScreenChange(before, seconds)
  Dim t0
  WaitScreenChange = False
  t0 = Timer
  Do While Timer - t0 < seconds
    If ScreenNo() <> before Then
      WaitScreenChange = True
      Exit Function
    End If
    If Not Find("wnd[1]") Is Nothing Then Exit Function
    WScript.Sleep 400
  Loop
End Function

' ---- the Excel list: one row per plant ----
Function FindCol(ws, names, fallback)
  Dim c, lastCol, v, i
  FindCol = fallback
  lastCol = ws.Cells(1, ws.Columns.Count).End(-4159).Column
  For c = 1 To lastCol
    v = LCase(Trim(CStr(ws.Cells(1, c).Value)))
    For i = 0 To UBound(names)
      If v = names(i) Then
        FindCol = c
        Exit Function
      End If
    Next
  Next
End Function

' row number -> "vendor|company code|purchasing org|plant"
Function ReadVendors()
  Dim xl, wb, ws, lastRow, r, v, d, tmpCopy, openPath, cV, cC, cP, cL, ccVal, poVal, plVal
  Set d = CreateObject("Scripting.Dictionary")
  Set xl = CreateObject("Excel.Application")
  xl.Visible = False
  xl.DisplayAlerts = False
  ' read a private copy in the temp folder: avoids OneDrive sync locks and the file being open in another Excel
  tmpCopy = fso.BuildPath(fso.GetSpecialFolder(2).Path, "avsf-list-" & Int(Timer * 100) & "." & fso.GetExtensionName(VENDOR_FILE))
  openPath = VENDOR_FILE
  On Error Resume Next
  fso.CopyFile VENDOR_FILE, tmpCopy, True
  If Err.Number = 0 Then openPath = tmpCopy
  Err.Clear
  On Error GoTo 0
  Set wb = xl.Workbooks.Open(openPath, 0, True)
  Set ws = wb.Worksheets(1)
  lastRow = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
  cV = FindCol(ws, Array("vendor #", "vendor", "vendor number", "vendor no", "lifnr", "supplier"), 1)
  cC = FindCol(ws, Array("company code", "cc", "company", "bukrs", "co code"), 2)
  cP = FindCol(ws, Array("purchasing org", "purchasing organization", "purchasing org.", "purch org", "purch. org", "porg", "ekorg"), 3)
  cL = FindCol(ws, Array("plant", "plant number", "plant #", "plant no", "werks"), 4)
  For r = 1 To lastRow
    v = Trim(CStr(ws.Cells(r, cV).Value))
    If IsVendorNumber(v) Then
      ccVal = Trim(CStr(ws.Cells(r, cC).Value))
      If ccVal = "" Then ccVal = DEFAULT_CC
      poVal = UCase(Trim(CStr(ws.Cells(r, cP).Value)))
      plVal = UCase(Trim(CStr(ws.Cells(r, cL).Value)))
      d.Add r, Right("0000000000" & v, 10) & "|" & ccVal & "|" & poVal & "|" & plVal
    End If
  Next
  wb.Close False
  xl.Quit
  On Error Resume Next
  If openPath <> VENDOR_FILE Then fso.DeleteFile openPath, True
  Err.Clear
  On Error GoTo 0
  Set ReadVendors = d
End Function

' report for CHECK_ONLY = True
Sub CheckOnlyReport()
  Dim vend, kk, vpp, bad, total, txt
  Set vend = ReadVendors()
  total = vend.Count
  bad = ""
  For Each kk In vend.Keys
    vpp = Split(vend(kk), "|")
    If vpp(2) = "" Or vpp(3) = "" Then bad = bad & vbCrLf & "  row " & kk & ": vendor " & vpp(0) & " has no purchasing org or no plant"
  Next
  txt = "All checks passed." & vbCrLf & vbCrLf & gSapInfo & vbCrLf & "Logs folder: " & logDir & vbCrLf & "List: " & VENDOR_FILE & " (" & total & " rows)"
  If bad <> "" Then
    txt = txt & vbCrLf & vbCrLf & "ROWS WITH MISSING DATA:" & bad
    MsgBox txt, 48, "Add plants"
    Log "Check only: " & gSapInfo & "; " & total & " rows; ROWS WITH MISSING DATA:" & bad
  Else
    txt = txt & vbCrLf & vbCrLf & "Nothing was changed in SAP. Set CHECK_ONLY = False to run the script."
    MsgBox txt, 64, "Add plants"
    Log "Check only: " & gSapInfo & "; " & total & " rows; all rows complete"
  End If
End Sub

' one line per Excel row in the results list (a CSV that opens in Excel) and in the log
Sub AddResult(rowNo, lifnr, cc, po, plant, status, note, secs)
  Dim line
  line = Q(Now) & "," & Q(rowNo) & "," & Q(lifnr) & "," & Q(cc) & "," & Q(po) & "," & Q(plant) & "," & Q(status) & "," & Q(note) & "," & Q(secs)
  WriteCsvLine resultsFile, line
  WriteCsvLine historyFile, line
  resultLines = resultLines & vbCrLf & Pad(status, 10) & Pad("row " & rowNo, 8) & Pad(lifnr, 12) & Pad("CC " & cc, 9) & Pad(po, 7) & Pad(plant, 7) & Left(note, 90)
End Sub

' XK02 remembers the last view selection, so every view checkbox is set explicitly: ONLY Purchasing data is ticked
Sub SetViewChecks(node)
  Dim i, n, c, want
  On Error Resume Next
  If node.Type = "GuiCheckBox" Then
    want = (InStr(node.Id, "RF02K-D0310") > 0)
    node.selected = want
    Err.Clear
  Else
    n = node.Children.Count
    If Err.Number = 0 Then
      For i = 0 To n - 1
        Set c = node.Children(CLng(i))
        SetViewChecks c
      Next
    End If
    Err.Clear
  End If
  On Error GoTo 0
End Sub

' leaves the vendor without saving anything. If SAP asks a question we never answer it (no Yes/Enter): the run stops.
Sub LeaveVendor()
  Dim t
  ClosePopups
  If SetText("wnd[0]/tbar[0]/okcd", "/n") Then SendKey "wnd[0]", 0
  WScript.Sleep 1500
  If Not Find("wnd[1]") Is Nothing Then
    Trace "SAP is asking something while leaving: " & PopupTitle(1) & " - " & PopupMessage(1)
    ClosePopup 1
    gStuck = True
  End If
End Sub

' the real work for one row; True when the plant was added (or, in dry run, when the plant popup opened)
Function DoVendorWork(lifnr, cc, ekorg, plant, ByRef msg)
  Dim t, ready, title, scr, initScreen, i, st, stText, readBack, why, txt
  DoVendorWork = False
  gAlready = False
  msg = ""
  gT0 = Timer: gTLast = Timer
  If Find("wnd[0]") Is Nothing Then WScript.Sleep 5000
  If Find("wnd[0]") Is Nothing Then msg = "SAP session is no longer available (logged off?)": Exit Function
  ClosePopups

  ' 1. start screen: vendor, purchasing org, ONLY the Purchasing data view
  Trace "opening " & TCODE & " for vendor " & lifnr & ", purchasing org " & ekorg & ", plant " & plant
  If Not SetText("wnd[0]/tbar[0]/okcd", "/n" & TCODE) Then msg = gErr: Exit Function
  If Not SendKey("wnd[0]", 0) Then msg = gErr: Exit Function
  If WaitFor(LIFNR_ID, 60) Is Nothing Then msg = TCODE & " start screen did not appear (window title: " & TitleText() & ")": Exit Function
  initScreen = ScreenNo()
  If Not SetText(LIFNR_ID, lifnr) Then msg = gErr: Exit Function
  If cc <> "" Then SetText "wnd[0]/usr/ctxtRF02K-BUKRS", cc
  If Not SetText("wnd[0]/usr/ctxtRF02K-EKORG", ekorg) Then msg = gErr: Exit Function
  If Find(PURCH_CHECK) Is Nothing Then
    Trace "showing the view selection (F8)"
    If Not SendKey("wnd[0]", 8) Then msg = gErr: Exit Function
    If WaitFor(PURCH_CHECK, 20) Is Nothing Then msg = "the Purchasing data checkbox did not appear": Exit Function
  End If
  SetViewChecks session.findById("wnd[0]/usr")
  If Not IsTicked(PURCH_CHECK) Then msg = "could not tick the Purchasing data view on the start screen": Exit Function
  Trace "view selected: only Purchasing data"
  If Not SendKey("wnd[0]", 0) Then msg = gErr: Exit Function

  ' 2. wait for the purchasing data screen
  ready = False
  t = Timer
  Do While Timer - t < WAIT_SECS
    If Not Find("wnd[1]") Is Nothing Then
      title = PopupTitle(1)
      If InStr(LCase(title), "attachment list") > 0 Then
        ClosePopup 1
      Else
        msg = "unexpected popup while opening the vendor: " & title & " - " & PopupMessage(1)
        Exit Function
      End If
    End If
    If StatusError() <> "" Then msg = "SAP message: " & StatusError(): Exit Function
    If ScreenNo() <> initScreen And Find(LIFNR_ID) Is Nothing And Find("wnd[1]") Is Nothing Then
      ready = True
      Exit Do
    End If
    WScript.Sleep 500
  Loop
  If Not ready Then msg = "the purchasing data screen did not open within " & WAIT_SECS & " s (window title: " & TitleText() & ")": Exit Function
  WaitIdle 20
  Trace "purchasing data screen is open (" & TitleText() & ")"
  DumpAppToolbar

  ' 3. toolbar button 18. Then SAP either asks a question first and shows the plant popup (the recording pressed the
  '    question's first button), or toolbar button 5 is needed to open the plant popup.
  scr = ScreenNo()
  If Not Press("wnd[0]/tbar[1]/btn[18]") Then msg = gErr: Exit Function
  WaitIdle 20
  Trace "after toolbar button 18 = Different Data (window title: " & TitleText() & ")"
  If Not WaitPlantPopup(10, why) Then
    If Not Find("wnd[1]") Is Nothing Then msg = why: Exit Function
    Trace "no popup yet: trying menu Extras > Different Data"
    Err.Clear
    On Error Resume Next
    session.findById("wnd[0]/mbar/menu[3]/menu[8]").select
    If Err.Number <> 0 Then Trace "   menu did not work: " & Err.Description
    Err.Clear
    On Error GoTo 0
    WaitIdle 20
    If Not WaitPlantPopup(15, why) Then
      If Not Find("wnd[1]") Is Nothing Then msg = why: Exit Function
      Trace "still no popup: sending Shift+F6 to the window"
      SendKey "wnd[0]", 18
      WaitIdle 20
      If Not WaitPlantPopup(25, why) Then msg = "the plant popup did not open after Different Data (button, menu and Shift+F6). " & why: Exit Function
    End If
  End If
  Trace "plant popup is open"

  If DRY_RUN Then
    msg = "dry run: the plant popup opened (nothing added)"
    DoVendorWork = True
    Exit Function
  End If

  ' 4. fill the popup as recorded
  If Not SetChecked(PLANT_POPUP_CHK, True) Then msg = gErr: Exit Function
  If Not SetChecked("wnd[1]/usr/chkWRF02K-HINZP", True) Then msg = gErr: Exit Function
  If Not SetText(PLANT_TABLE, plant) Then msg = gErr: Exit Function
  readBack = ""
  On Error Resume Next
  readBack = UCase(Trim(session.findById(PLANT_TABLE).text))
  Err.Clear
  On Error GoTo 0
  If readBack <> UCase(plant) Then msg = "the plant was not accepted in the popup (field shows '" & readBack & "')": Exit Function
  On Error Resume Next
  session.findById("wnd[1]/usr/chkWRF02K-HINZP").setFocus
  Err.Clear
  On Error GoTo 0
  Trace "popup filled, pressing OK"
  If Not Press("wnd[1]/tbar[0]/btn[0]") Then msg = gErr: Exit Function
  t = Timer
  Do While Timer - t < 30
    If Not Find("wnd[2]") Is Nothing Then
      txt = PopupTitle(2) & " - " & PopupMessage(2)
      If LooksLikeExists(txt) Then
        Trace "SAP says: " & txt & "  -> closing the popups with X and going on"
        DoVendorWork = MarkExists(txt, plant, msg)
      Else
        msg = "SAP popup after adding the plant: " & txt
      End If
      Exit Function
    End If
    If Find("wnd[1]") Is Nothing Then Exit Do
    If StatusError() <> "" Then
      txt = StatusError()
      If LooksLikeExists(txt) Then
        DoVendorWork = MarkExists(txt, plant, msg)
      Else
        msg = "SAP message in the plant popup: " & txt
      End If
      Exit Function
    End If
    WScript.Sleep 500
  Loop
  If Not Find("wnd[1]") Is Nothing Then msg = "the plant popup did not close: " & PopupMessage(1) & " (status bar: " & StatusText() & ")": Exit Function
  If StatusError() <> "" Then
    txt = StatusError()
    If LooksLikeExists(txt) Then DoVendorWork = MarkExists(txt, plant, msg) Else msg = "SAP message: " & txt
    Exit Function
  End If
  WaitIdle 20

  ' 5. the Enter presses of the recordings (two or three), checking for errors and questions after each
  For i = 1 To 3
    If Not SendKey("wnd[0]", 0) Then msg = gErr: Exit Function
    WaitIdle 20
    If Not Find("wnd[1]") Is Nothing Then
      txt = PopupTitle(1) & " - " & PopupMessage(1)
      If LooksLikeExists(txt) Then
        DoVendorWork = MarkExists(txt, plant, msg)
      Else
        msg = "unexpected popup after Enter " & i & ": " & txt
      End If
      Exit Function
    End If
    If StatusError() <> "" Then
      txt = StatusError()
      If LooksLikeExists(txt) Then
        DoVendorWork = MarkExists(txt, plant, msg)
      Else
        msg = "SAP message after Enter " & i & ": " & txt
      End If
      Exit Function
    End If
    Trace "after Enter " & i & " (window title: " & TitleText() & ", status bar: " & StatusText() & ")"
  Next

  ' 6. Save; SAP goes back to the start screen and shows a message
  Trace "saving"
  If Not Press("wnd[0]/tbar[0]/btn[11]") Then msg = gErr: Exit Function
  t = Timer
  Do While Timer - t < 60
    If Not Find("wnd[1]") Is Nothing Then
      msg = "popup after Save: " & PopupTitle(1) & " - " & PopupMessage(1)
      Exit Function
    End If
    st = StatusType()
    If st = "E" Or st = "A" Then
      msg = "SAP error on Save: " & StatusText()
      Exit Function
    End If
    If Not Find(LIFNR_ID) Is Nothing Then Exit Do
    WScript.Sleep 500
  Loop
  If Find(LIFNR_ID) Is Nothing Then msg = "the screen did not close after Save (status bar: " & StatusText() & ")": Exit Function
  stText = StatusText()
  st = StatusType()
  If st = "E" Or st = "A" Then msg = "SAP error on Save: " & stText: Exit Function
  If InStr(LCase(stText), "no change") > 0 Then msg = "SAP reports that nothing was changed: " & stText: Exit Function
  msg = "plant " & plant & " added to vendor " & lifnr & " / purchasing org " & ekorg & " (SAP: " & stText & ")"
  DoVendorWork = True
End Function

Function DoVendor(lifnr, cc, ekorg, plant, ByRef msg)
  DoVendor = DoVendorWork(lifnr, cc, ekorg, plant, msg)
  LeaveVendor
End Function

Function IIfStatus()
  If gAlready Then IIfStatus = "ALREADY EXISTS" Else IIfStatus = "OK"
End Function

Function IIf2(flag)
  If flag Then IIf2 = " (stopped early)" Else IIf2 = ""
End Function

' ---- running from inside a zip (Windows opens it from a temp folder): the lists / logs folders do not exist there ----
If InStr(LCase(ScriptDir()), ".zip") > 0 Or InStr(LCase(ScriptDir()), "\appdata\local\temp") > 0 Then
  MsgBox "This script is running from inside a zip file (a temporary folder)." & vbCrLf & vbCrLf & "Right-click the zip > Extract All, move the script to your SAP-scripts folder (next to the lists folder) and run it from there." & vbCrLf & vbCrLf & "Now running from: " & ScriptDir(), 48, "Add plants"
  WScript.Quit 1
End If

' ---- only one copy may run: several copies pressing the same SAP window at once make everything fail ----
If InstancesRunning() > 1 Then
  Log "STOPPED: another copy of this script is already running."
  MsgBox "Another copy of this script is already running." & vbCrLf & "Press Ctrl+Shift+Esc, end every wscript.exe under Details/Processes, then start it again.", 48, "Add plants"
  WScript.Quit 1
End If

' ---- start-up check (also attaches to the SAP session) ----
Dim pfProblems
pfProblems = Preflight()
If pfProblems <> "" Then
  Log "START-UP CHECK FAILED:" & pfProblems
  MsgBox "The script cannot start yet. Please fix:" & vbCrLf & pfProblems, 48, "Add plants"
  WScript.Quit 1
End If
Log "Start-up check passed: " & gSapInfo & " | list: " & VENDOR_FILE
If CHECK_ONLY Then
  CheckOnlyReport
  WScript.Quit 0
End If
session.findById("wnd[0]").maximize

Dim vendors, k, done, okCount, failCount, fails, msg, started, stoppedEarly, doneDict, doneKey, skipped, tsf, parts, vp, failList, occ, occKey, processed, stampNow, histHeader, notRun, existsCount
existsCount = 0: done = 0: okCount = 0: failCount = 0: fails = 0: stoppedEarly = False: failList = ""
Set doneDict = CreateObject("Scripting.Dictionary")
skipped = 0
If SKIP_DONE And fso.FileExists(doneFile) Then
  Set tsf = fso.OpenTextFile(doneFile, 1)
  Do While Not tsf.AtEndOfStream
    parts = Split(tsf.ReadLine, "|")
    If UBound(parts) >= 4 Then doneDict(parts(0) & "|" & parts(1) & "|" & parts(2) & "|" & parts(3) & "|" & parts(4)) = True
  Loop
  tsf.Close
End If
Set vendors = ReadVendors()
If DRY_RUN Then runLabel = "DRY RUN" Else runLabel = "REAL RUN"
' results list: one CSV per run plus a running history of all runs (both open in Excel)
stampNow = Year(Date) & Right("0" & Month(Date), 2) & Right("0" & Day(Date), 2) & "-" & Right("0" & Hour(Now), 2) & Right("0" & Minute(Now), 2) & Right("0" & Second(Now), 2)
resultsFile = fso.BuildPath(logDir, "plants-results-" & stampNow & ".csv")
historyFile = fso.BuildPath(logDir, "plants-results-history.csv")
histHeader = "Time,Excel row,Vendor,Company code,Purchasing org,Plant,Status,Message,Seconds"
WriteCsvLine resultsFile, histHeader
If Not fso.FileExists(historyFile) Then WriteCsvLine historyFile, histHeader
resultLines = ""
Set occ = CreateObject("Scripting.Dictionary")
Set processed = CreateObject("Scripting.Dictionary")
Log "===== " & runLabel & ": " & vendors.Count & " rows in " & VENDOR_FILE & " | " & TCODE & " ====="

For Each k In vendors.Keys
  vp = Split(vendors(k), "|")
  occKey = vp(0) & "|" & vp(1) & "|" & vp(2) & "|" & vp(3)
  If k >= START_ROW Then
    doneKey = occKey & "|" & TodayStamp()
    If occ.Exists(occKey) Then
      skipped = skipped + 1
      processed(k) = True
      Log "row " & k & "  vendor " & vp(0) & "  SKIPPED  same vendor / company code / purchasing org / plant as row " & occ(occKey)
      AddResult k, vp(0), vp(1), vp(2), vp(3), "SKIPPED", "duplicate of row " & occ(occKey) & " in this list", 0
    ElseIf vp(2) = "" Or vp(3) = "" Then
      occ(occKey) = k
      failCount = failCount + 1
      processed(k) = True
      Log "row " & k & "  vendor " & vp(0) & "  FAILED   the purchasing org or the plant is blank"
      failList = failList & vbCrLf & "row " & k & "  vendor " & vp(0) & ": the purchasing org or the plant is blank"
      AddResult k, vp(0), vp(1), vp(2), vp(3), "FAILED", "the purchasing org or the plant is blank", 0
    ElseIf SKIP_DONE And doneDict.Exists(doneKey) Then
      occ(occKey) = k
      skipped = skipped + 1
      processed(k) = True
      Log "row " & k & "  vendor " & vp(0) & "  SKIPPED  already done today (plant " & vp(3) & ", purchasing org " & vp(2) & ")"
      AddResult k, vp(0), vp(1), vp(2), vp(3), "SKIPPED", "already done today", 0
    Else
      occ(occKey) = k
      If MAX_VENDORS > 0 And done >= MAX_VENDORS Then Exit For
      done = done + 1
      processed(k) = True
      started = Timer
      msg = ""
      If DoVendor(vp(0), vp(1), vp(2), vp(3), msg) Then
        If gAlready Then existsCount = existsCount + 1 Else okCount = okCount + 1
        fails = 0
        Log "row " & k & "  vendor " & vp(0) & "  " & IIfStatus() & "   " & IIfCC(vp(1)) & " purchasing org " & vp(2) & ", plant " & vp(3) & "  " & msg & "  (" & Int(Timer - started) & " s)"
        If DRY_RUN Then
          AddResult k, vp(0), vp(1), vp(2), vp(3), "DRY RUN OK", msg, Int(Timer - started)
        Else
          AddResult k, vp(0), vp(1), vp(2), vp(3), IIfStatus(), msg, Int(Timer - started)
          Set tsf = fso.OpenTextFile(doneFile, 8, True)
          tsf.WriteLine doneKey & "|" & Now
          tsf.Close
          doneDict(doneKey) = True
        End If
      Else
        failCount = failCount + 1
        fails = fails + 1
        Log "row " & k & "  vendor " & vp(0) & "  FAILED   " & IIfCC(vp(1)) & " purchasing org " & vp(2) & ", plant " & vp(3) & "  " & msg
        failList = failList & vbCrLf & "row " & k & "  vendor " & vp(0) & " plant " & vp(3) & ": " & msg
        AddResult k, vp(0), vp(1), vp(2), vp(3), "FAILED", msg, Int(Timer - started)
        If InStr(msg, "no longer available") > 0 Then
          stoppedEarly = True
          Log "Stopped: the SAP session is gone."
          Exit For
        End If
        If gStuck Then
          stoppedEarly = True
          Log "Stopped: SAP is still waiting on a dialog or inside the vendor (nothing was saved). Close it by hand and rerun from this row."
          Exit For
        End If
        If fails >= MAX_FAILS_IN_ROW Then
          stoppedEarly = True
          Log "Stopped after " & fails & " failures in a row."
          Exit For
        End If
      End If
    End If
  End If
Next

' rows that were not reached (stopped early or MAX_VENDORS) are listed too, so the list is complete
notRun = 0
For Each k In vendors.Keys
  If k >= START_ROW And Not processed.Exists(k) Then
    vp = Split(vendors(k), "|")
    notRun = notRun + 1
    AddResult k, vp(0), vp(1), vp(2), vp(3), "NOT RUN", "not reached (run stopped early or MAX_VENDORS reached)", 0
  End If
Next

Log "RESULT LIST (" & runLabel & "):" & vbCrLf & Pad("STATUS", 10) & Pad("ROW", 8) & Pad("VENDOR", 12) & Pad("COMPANY", 9) & Pad("PORG", 7) & Pad("PLANT", 7) & "MESSAGE" & resultLines
Log "===== finished: " & okCount & " ok, " & existsCount & " already existed, " & failCount & " failed, " & skipped & " skipped, " & notRun & " not run" & IIf2(stoppedEarly) & " ====="
Dim summary, icon
summary = runLabel & " finished." & vbCrLf & okCount & " ok, " & existsCount & " already existed (skipped), " & failCount & " failed, " & skipped & " skipped, " & notRun & " not run" & IIf2(stoppedEarly) & "."
icon = 64
If failCount > 0 Or stoppedEarly Then
  If failList <> "" Then summary = summary & vbCrLf & vbCrLf & "PROBLEMS - please check:" & failList
  icon = 16
End If
If skipped > 0 Then summary = summary & vbCrLf & vbCrLf & "Skipped = already done TODAY or a repeated row. To repeat, delete logs\add-plants-done.txt or set SKIP_DONE = False."
summary = summary & vbCrLf & vbCrLf & "Result list (open in Excel): " & resultsFile & vbCrLf & "Log: " & logPath
MsgBox summary, icon, "Add plants"
