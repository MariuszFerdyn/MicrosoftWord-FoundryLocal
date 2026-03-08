'=============================================================================
' FoundryAI - Word VBA Module  (v4.3)
' Integrates Microsoft Foundry Local with Word via OpenAI-compatible API
'
' KEY INSIGHT: Foundry Local uses short ALIASES in the CLI (phi-4, qwen2.5-coder-7b)
' but the REST API requires the FULL MODEL ID (phi-4-openvino-gpu:1).
' This macro always queries /v1/models first to get the real running model ID.
'
' A model must be actively running before API calls work:
'   foundry model run phi-3-mini-128k
'
' Settings persisted in Windows Registry:
'   HKCU\Software\VB and VBA Program Settings\FoundryAI\Config
'
' Keyboard shortcuts:
'   Alt+0  Help            Alt+1  Summarize       Alt+2  Compose Chapter
'   Alt+3  Fix Grammar     Alt+4  Improve Text    Alt+5  Extend Idea
'   Alt+8  Select Model    Alt+9  Configure Port
'=============================================================================
Option Explicit

Private g_Log As String     ' Module-level log buffer - must be here at top

' ---- CONFIGURATION ----------------------------------------------------------
Private Const MAX_TOKENS    As Long   = 4096
Private Const TEMPERATURE   As Double = 0.7
Private Const REG_APP       As String = "FoundryAI"
Private Const REG_SECTION   As String = "Config"
Private Const SCAN_PORTS    As String = "51512,51513,51514,51515,51516,51517,51518,51519,51520,5000,8080,8000"

' Alias → full Model ID map (from: foundry cache ls)
' Left side  = CLI alias used in Alt+8 menu
' Right side = full Model ID used in API requests
Private Const MODEL_MAP As String = _
    "phi-4=phi-4-openvino-gpu:1|" & _
    "deepseek-r1-14b=DeepSeek-R1-Distill-Qwen-14B-openvino-gpu:1|" & _
    "deepseek-r1-7b=DeepSeek-R1-Distill-Qwen-7B-openvino-gpu:1|" & _
    "phi-3-mini-128k=Phi-3-mini-128k-instruct-openvino-gpu:1|" & _
    "qwen2.5-coder-7b=qwen2.5-coder-7b-instruct-openvino-gpu:2"
' -----------------------------------------------------------------------------


'=== STARTUP ==================================================================

Public Sub AutoExec()
    On Error Resume Next
    CustomizationContext = NormalTemplate

    Dim kb As KeyBinding
    For Each kb In KeyBindings
        Select Case kb.Command
            Case "AI_Help", "AI_Summarize", "AI_ComposeChapter", _
                 "AI_FixGrammar", "AI_ImproveText", "AI_ExtendIdea", _
                 "AI_SelectModel", "AI_ConfigurePort"
                kb.Disable
        End Select
    Next kb

    KeyBindings.Add wdKeyCategoryMacro, "AI_Help",           BuildKeyCode(wdKeyAlt, wdKey0)
    KeyBindings.Add wdKeyCategoryMacro, "AI_Summarize",      BuildKeyCode(wdKeyAlt, wdKey1)
    KeyBindings.Add wdKeyCategoryMacro, "AI_ComposeChapter", BuildKeyCode(wdKeyAlt, wdKey2)
    KeyBindings.Add wdKeyCategoryMacro, "AI_FixGrammar",     BuildKeyCode(wdKeyAlt, wdKey3)
    KeyBindings.Add wdKeyCategoryMacro, "AI_ImproveText",    BuildKeyCode(wdKeyAlt, wdKey4)
    KeyBindings.Add wdKeyCategoryMacro, "AI_ExtendIdea",     BuildKeyCode(wdKeyAlt, wdKey5)
    KeyBindings.Add wdKeyCategoryMacro, "AI_SelectModel",    BuildKeyCode(wdKeyAlt, wdKey8)
    KeyBindings.Add wdKeyCategoryMacro, "AI_ConfigurePort",  BuildKeyCode(wdKeyAlt, wdKey9)
    On Error GoTo 0

    ' Defer the startup screen by 2 seconds so Word finishes initializing
    Application.OnTime When:=Now + TimeValue("00:00:02"), Name:="AI_Help"
End Sub


'=== REGISTRY =================================================================

Private Sub Reg_Save(key As String, value As String)
    SaveSetting REG_APP, REG_SECTION, key, value
End Sub

Private Function Reg_Load(key As String, default_ As String) As String
    Reg_Load = GetSetting(REG_APP, REG_SECTION, key, default_)
End Function

Private Function GetBaseURL() As String
    GetBaseURL = "http://127.0.0.1:" & Reg_Load("Port", "51512") & "/v1"
End Function


'=== MODEL ID RESOLUTION ======================================================
'
' Foundry CLI uses short aliases. The REST API requires full model IDs.
' Resolution order:
'   1. Query /v1/models - use whatever is currently running (most reliable)
'   2. Look up alias in MODEL_MAP - translate alias to known full ID
'   3. Use saved alias as-is (last resort)

Private Function ResolveModelID(alias As String) As String
    ' Step 1: Query the live API - this returns the actual running model ID
    Dim liveID As String
    liveID = GetFirstRunningModelID()
    If liveID <> "" Then
        ' If the saved alias matches what's running, use the live ID
        ' (handles any model regardless of version suffix)
        If InStr(LCase(liveID), LCase(StripVersion(alias))) > 0 Then
            ResolveModelID = liveID
            Exit Function
        End If
        ' A different model is running - still use its live ID
        ' (user may have run a different model in terminal)
        ResolveModelID = liveID
        Exit Function
    End If

    ' Step 2: Translate via MODEL_MAP
    Dim mapped As String
    mapped = AliasToModelID(alias)
    If mapped <> "" Then
        ResolveModelID = mapped
        Exit Function
    End If

    ' Step 3: Use alias as-is
    ResolveModelID = alias
End Function


Private Function GetFirstRunningModelID() As String
    ' Queries /v1/models and returns the first model ID found
    On Error GoTo Failed
    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.Open "GET", GetBaseURL() & "/models", False
    http.SetTimeouts 1000, 1000, 0, 4000
    http.Send
    If http.Status <> 200 Then GoTo Failed

    Dim json As String : json = http.ResponseText
    ' Extract first "id" value from JSON
    Dim idPos As Long : idPos = InStr(json, """id"":""")
    If idPos > 0 Then
        idPos = idPos + 6
        Dim endPos As Long : endPos = InStr(idPos, json, """")
        If endPos > idPos Then
            GetFirstRunningModelID = Mid(json, idPos, endPos - idPos)
            Exit Function
        End If
    End If

Failed:
    GetFirstRunningModelID = ""
End Function


Private Function AliasToModelID(alias As String) As String
    ' Looks up alias in MODEL_MAP constant
    Dim entries() As String
    entries = Split(MODEL_MAP, "|")
    Dim i As Integer
    For i = 0 To UBound(entries)
        Dim parts() As String
        parts = Split(entries(i), "=")
        If UBound(parts) = 1 Then
            If LCase(Trim(parts(0))) = LCase(Trim(alias)) Then
                AliasToModelID = Trim(parts(1))
                Exit Function
            End If
        End If
    Next i
    AliasToModelID = ""
End Function


Private Function StripVersion(s As String) As String
    ' Strips -openvino-gpu:N suffix for loose matching
    Dim pos As Long
    pos = InStr(LCase(s), "-openvino")
    If pos > 0 Then
        StripVersion = Left(s, pos - 1)
    Else
        StripVersion = s
    End If
End Function


Private Function GetActiveAlias() As String
    ' Returns the human-readable alias (for display in status bar / help)
    Dim v As String
    On Error Resume Next
    v = ActiveDocument.Variables("FoundryAlias").Value
    On Error GoTo 0
    If v = "" Then v = Reg_Load("Alias", "phi-3-mini-128k")
    GetActiveAlias = v
End Function


'=== HELP (Alt+0) =============================================================

Public Sub AI_Help()
    Dim L  As String : L  = vbCrLf
    Dim S1 As String : S1 = "  " & String(23, "=")
    Dim S2 As String : S2 = "  " & String(23, "-")

    Dim runningID As String : runningID = GetFirstRunningModelID()
    Dim savedAlias As String : savedAlias = Reg_Load("Alias", "phi-3-mini-128k")
    Dim statusLine As String
    If runningID <> "" Then
        statusLine = runningID
    Else
        statusLine = "(none)  -- will auto-start '" & savedAlias & "' on next use"
    End If

    Dim m As String
    m = S1 & L
    m = m & "  FOUNDRY AI  v4.3  -  Keyboard Reference" & L
    m = m & S1 & L & L
    m = m & "  ACTIONS  (select text first)" & L
    m = m & S2 & L
    m = m & "  Alt+1   Summarize        condense to key points" & L
    m = m & "  Alt+2   Compose Chapter  expand notes to full text" & L
    m = m & "  Alt+3   Fix Grammar      correct errors in place" & L
    m = m & "  Alt+4   Improve Text     clarify, flow, polish" & L
    m = m & "  Alt+5   Extend Idea      append elaboration after" & L & L
    m = m & "  SETTINGS" & L
    m = m & S2 & L
    m = m & "  Alt+8   Select model (current: " & savedAlias & ")" & L
    m = m & "  Alt+9   Configure port  (auto-detect + auto-init)" & L
    m = m & "  Alt+0   This help screen" & L & L
    m = m & "  STATUS" & L
    m = m & S2 & L
    m = m & "  Running : " & statusLine & L
    m = m & "  Port    : " & Reg_Load("Port", "not set - press Alt+9") & L
    m = m & "  URL     : " & GetBaseURL() & L & L
    m = m & "  LAST LOG" & L
    m = m & S2 & L
    If g_Log = "" Then
        m = m & "  (no operations yet this session)" & L
    Else
        m = m & g_Log & L
    End If
    m = m & L & S1

    MsgBox m, vbInformation, "Foundry AI  v4.3  -  Alt+0 for help"
End Sub


'=== PORT CONFIGURATION (Alt+9) ===============================================

Public Sub AI_ConfigurePort()
    Dim L As String : L = vbCrLf

    Dim msg As String
    msg = "Configure Foundry Local port:" & L & L
    msg = msg & "  0   Auto-detect  (scans common ports)" & L
    msg = msg & "  or enter port number directly, e.g.: 51512" & L & L
    msg = msg & "Current URL: " & GetBaseURL() & L & L
    msg = msg & "Enter 0 to auto-detect, or port number:"

    Dim inp As String
    inp = InputBox(msg, "Foundry AI - Configure Port  (Alt+9)", "0")
    If inp = "" Then Exit Sub
    inp = Trim(inp)

    If inp = "0" Then
        SetStatus "Scanning for Foundry service..."
        Dim detected As String : detected = AutoDetectPort()
        If detected = "" Then
            ' Not found - try initialising the service automatically
            Log "port", "not found on scan - running foundry service init..."
            SetStatus "Running: foundry service init..."
            On Error Resume Next
            Dim wshP As Object : Set wshP = CreateObject("WScript.Shell")
            wshP.Run "cmd.exe /c foundry service init", 0, True
            On Error GoTo 0
            ' Wait a moment for the service to bind its port
            Log "port", "waiting 4s for service to start..."
            Dim wP As Single : wP = Timer + 4
            Do While Timer < wP : DoEvents : Loop
            ' Re-scan
            SetStatus "Re-scanning after service init..."
            detected = AutoDetectPort()
        End If
        If detected = "" Then
            ClearStatus
            MsgBox "Could not find Foundry Local even after 'foundry service init'." & L & L & _
                   "Check that foundry is installed:" & L & _
                   "    winget install Microsoft.FoundryLocal" & L & L & _
                   "--- Log ---" & L & g_Log, _
                   vbExclamation, "Foundry AI - Service Not Found"
            Exit Sub
        End If
        Reg_Save "Port", detected
        ClearStatus
        MsgBox "Foundry Local found!" & L & L & _
               "Port : " & detected & L & _
               "URL  : " & GetBaseURL(), _
               vbInformation, "Foundry AI - Port Detected"
    Else
        Dim port As Long
        On Error Resume Next
        port = CLng(inp)
        On Error GoTo 0
        If port < 1 Or port > 65535 Then
            MsgBox "Invalid port. Enter a number between 1 and 65535.", vbExclamation, "Foundry AI"
            Exit Sub
        End If
        SetStatus "Verifying port " & port & "..."
        If TestPort(CStr(port)) Then
            Reg_Save "Port", CStr(port)
            ClearStatus
            MsgBox "Port verified and saved." & L & L & _
                   "API URL : " & GetBaseURL(), vbInformation, "Foundry AI - Port Saved"
        Else
            ClearStatus
            Dim ans As VbMsgBoxResult
            ans = MsgBox("Foundry Local did not respond on port " & port & "." & L & L & _
                         "Save this port anyway?", vbQuestion + vbYesNo, "Foundry AI")
            If ans = vbYes Then Reg_Save "Port", CStr(port)
        End If
    End If
End Sub


Private Function AutoDetectPort() As String
    Dim ports() As String : ports = Split(SCAN_PORTS, ",")
    Dim i As Integer
    For i = 0 To UBound(ports)
        Dim p As String : p = Trim(ports(i))
        SetStatus "Scanning port " & p & "..."
        DoEvents
        If TestPort(p) Then
            AutoDetectPort = p
            Exit Function
        End If
    Next i
    AutoDetectPort = ""
End Function


Private Function TestPort(port As String) As Boolean
    On Error GoTo Failed
    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.Open "GET", "http://127.0.0.1:" & port & "/v1/models", False
    http.SetTimeouts 500, 500, 0, 3000
    http.Send
    If http.Status = 200 Then
        TestPort = True
        Exit Function
    End If
Failed:
    TestPort = False
End Function


'=== MODEL SELECTION (Alt+8) ==================================================

Public Sub AI_SelectModel()
    Dim L As String : L = vbCrLf

    ' Show what's currently running from the API
    Dim runningID As String : runningID = GetFirstRunningModelID()
    Dim runningLine As String
    If runningID <> "" Then
        runningLine = "Currently running: " & runningID
    Else
        runningLine = "Currently running: (none - run: foundry model run <alias>)"
    End If

    Dim msg As String
    msg = "Select model to use:" & L & L
    msg = msg & runningLine & L & L
    msg = msg & "  1   phi-4             balanced" & L
    msg = msg & "  2   deepseek-r1-14b   best quality, slower" & L
    msg = msg & "  3   deepseek-r1-7b    good quality, faster" & L
    msg = msg & "  4   phi-3-mini-128k   fastest, 128k context" & L
    msg = msg & "  5   qwen2.5-coder-7b  technical / code" & L & L
    msg = msg & "NOTE: You must also run the model in terminal:" & L
    msg = msg & "  foundry model run <alias>" & L & L
    msg = msg & "Enter number (1-5):"

    Dim n As String
    n = InputBox(msg, "Foundry AI - Select Model  (Alt+8)", "1")
    If n = "" Then Exit Sub

    Dim idx As Integer
    On Error Resume Next
    idx = CInt(Trim(n))
    On Error GoTo 0

    If idx < 1 Or idx > 5 Then
        MsgBox "Invalid choice. Enter a number between 1 and 5.", vbExclamation, "Foundry AI"
        Exit Sub
    End If

    Dim aliases(4) As String
    aliases(0) = "phi-4"
    aliases(1) = "deepseek-r1-14b"
    aliases(2) = "deepseek-r1-7b"
    aliases(3) = "phi-3-mini-128k"
    aliases(4) = "qwen2.5-coder-7b"

    Dim chosen As String : chosen = aliases(idx - 1)
    Reg_Save "Alias", chosen

    On Error Resume Next
    ActiveDocument.Variables("FoundryAlias").Value = chosen
    If Err.Number <> 0 Then ActiveDocument.Variables.Add "FoundryAlias", chosen
    On Error GoTo 0

    MsgBox "Model alias set to: " & chosen & L & L & _
           "It will be loaded automatically next time you use Alt+1-5.", _
           vbInformation, "Foundry AI"
    ClearStatus
End Sub


'=== SERVICE CHECK ============================================================

Private Function EnsureReady() As Boolean
    EnsureReady = False

    ' Check port
    ClearLog
    Log "ready", "checking service..."
    Dim port As String : port = Reg_Load("Port", "")
    If port = "" Then
        Log "port", "none saved - scanning..."
        port = AutoDetectPort()
        If port = "" Then
            Log "port", "not found - running foundry service init..."
            SetStatus "Running: foundry service init..."
            On Error Resume Next
            Dim wshE1 As Object : Set wshE1 = CreateObject("WScript.Shell")
            wshE1.Run "cmd.exe /c foundry service init", 0, True
            On Error GoTo 0
            Dim w1 As Single : w1 = Timer + 4
            Do While Timer < w1 : DoEvents : Loop
            port = AutoDetectPort()
        End If
        If port = "" Then
            ClearStatus
            MsgBox "Could not start Foundry Local." & vbCrLf & vbCrLf & _
                   "Check it is installed:" & vbCrLf & _
                   "    winget install Microsoft.FoundryLocal" & vbCrLf & vbCrLf & _
                   "--- Log ---" & vbCrLf & g_Log, _
                   vbExclamation, "Foundry AI - Service Not Found"
            Exit Function
        End If
        Reg_Save "Port", port
    Else
        Log "port", "saved=" & port & " - verifying..."
        If Not TestPort(port) Then
            Log "port", port & " not responding - rescanning"
            Dim newPort As String : newPort = AutoDetectPort()
            If newPort = "" Then
                Log "port", "rescan failed - running foundry service init..."
                SetStatus "Running: foundry service init..."
                On Error Resume Next
                Dim wshE2 As Object : Set wshE2 = CreateObject("WScript.Shell")
                wshE2.Run "cmd.exe /c foundry service init", 0, True
                On Error GoTo 0
                Dim w2 As Single : w2 = Timer + 4
                Do While Timer < w2 : DoEvents : Loop
                newPort = AutoDetectPort()
            End If
            If newPort = "" Then
                ClearStatus
                MsgBox "Foundry Local is not responding." & vbCrLf & vbCrLf & _
                       "Could not restart it automatically." & vbCrLf & vbCrLf & _
                       "Try: winget install Microsoft.FoundryLocal" & vbCrLf & vbCrLf & _
                       "--- Log ---" & vbCrLf & g_Log, _
                       vbExclamation, "Foundry AI - Connection Lost"
                Exit Function
            End If
            Reg_Save "Port", newPort
        End If
    End If

    ' Check a model is actually running
    Log "model", "querying running model..."
    Dim runningID As String : runningID = GetFirstRunningModelID()
    If runningID = "" Then
        Log "model", "none running"
    Else
        Log "model", runningID & " is running"
    End If
    If runningID = "" Then
        Dim alias As String : alias = Reg_Load("Alias", "phi-3-mini-128k")
        Log "model", "not running - launching: " & alias
        If Not LaunchModel(alias) Then
            ClearStatus
            Exit Function
        End If
    End If

    EnsureReady = True
End Function


'=== MODEL LAUNCHER ===========================================================

Private Function LaunchModel(alias As String) As Boolean
    LaunchModel = False
    Dim L As String : L = vbCrLf

    ' ── Step 1: check if model is in local cache ───────────────────────────────
    Log "cache", "checking if " & alias & " is cached..."
    If Not IsModelCached(alias) Then
        Log "cache", alias & " not found in cache - downloading..."
        If Not DownloadModel(alias) Then Exit Function
    Else
        Log "cache", alias & " found in cache"
    End If

    ' ── Step 2: launch the model (unloads any currently running model) ─────────
    Log "launch", "foundry model run " & alias
    SetStatus "Starting: " & alias & "..."

    On Error GoTo LaunchFailed
    Shell "cmd.exe /c foundry model run " & alias, vbHide
    On Error GoTo 0

    ' ── Step 3: poll /v1/models until model appears (up to 90 seconds) ─────────
    Dim deadline  As Single  : deadline  = Timer + 90
    Dim elapsed   As Integer : elapsed   = 0
    Dim found     As Boolean : found     = False
    Dim modelID   As String
    Dim waitUntil As Single

    Do While Timer < deadline
        elapsed = 90 - CInt(deadline - Timer)
        Log "launch", "waiting for " & alias & "... (" & elapsed & "s)"
        waitUntil = Timer + 3
        Do While Timer < waitUntil : DoEvents : Loop
        modelID = GetFirstRunningModelID()
        If modelID <> "" Then
            Log "launch", "ready: " & modelID
            found = True
            Exit Do
        End If
    Loop

    If Not found Then
        MsgBox "Model did not start within 90 seconds." & L & L & _
               "Try manually:" & L & _
               "    foundry model run " & alias & L & L & _
               "Then press Alt+1 again." & L & L & _
               "--- Log ---" & L & g_Log, _
               vbExclamation, "Foundry AI - Start Timeout"
        Exit Function
    End If

    LaunchModel = True
    Exit Function

LaunchFailed:
    MsgBox "Could not launch foundry." & L & L & _
           "Make sure 'foundry' is on your PATH." & L & L & _
           "Error: " & Err.Description, _
           vbExclamation, "Foundry AI - Launch Failed"
End Function


Private Function IsModelCached(alias As String) As Boolean
    ' Runs: foundry cache ls > tempfile
    ' Parses output for the alias name
    IsModelCached = False
    On Error GoTo Failed

    Dim tmpFile As String
    tmpFile = Environ("TEMP") & "\foundry_cache_" & CStr(CLng(Timer * 100)) & ".txt"

    Dim wsh As Object
    Set wsh = CreateObject("WScript.Shell")
    ' Run synchronously (last arg = True = wait for completion)
    wsh.Run "cmd.exe /c foundry cache ls > """ & tmpFile & """ 2>&1", 0, True

    ' Read output
    Dim fso As Object : Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(tmpFile) Then GoTo Failed
    Dim ts As Object  : Set ts = fso.OpenTextFile(tmpFile, 1)
    Dim content As String : content = ts.ReadAll
    ts.Close
    fso.DeleteFile tmpFile

    Log "cache", "cache ls output: " & Left(Replace(content, vbCrLf, " | "), 200)

    ' Check if alias appears in the output
    If InStr(LCase(content), LCase(alias)) > 0 Then
        IsModelCached = True
    End If
    Exit Function

Failed:
    ' If we can't check, assume cached and let run handle it
    Log "cache", "could not check cache - assuming cached"
    IsModelCached = True
End Function


Private Function DownloadModel(alias As String) As Boolean
    DownloadModel = False
    Dim L As String : L = vbCrLf

    ' Ask user first — downloads can be several GB
    Dim ans As VbMsgBoxResult
    ans = MsgBox("Model '" & alias & "' is not downloaded yet." & L & L & _
                 "Download it now? This may take several minutes" & L & _
                 "depending on model size and your connection." & L & L & _
                 "Word will be unresponsive during download." & L & _
                 "(You can see progress in the status bar)", _
                 vbQuestion + vbYesNo, "Foundry AI - Download Required")
    If ans = vbNo Then Exit Function

    Log "download", "foundry model download " & alias & " - starting..."
    SetStatus "Downloading: " & alias & " (may take several minutes)..."

    ' Run synchronously — VBA waits until download completes
    On Error GoTo DownloadFailed
    Dim wsh As Object
    Set wsh = CreateObject("WScript.Shell")
    Dim exitCode As Long
    exitCode = wsh.Run("cmd.exe /c foundry model download " & alias, 0, True)
    On Error GoTo 0

    If exitCode <> 0 Then
        Log "download", "download exited with code " & exitCode
        MsgBox "Download failed (exit code " & exitCode & ")." & L & L & _
               "Try manually:" & L & _
               "    foundry model download " & alias & L & L & _
               "--- Log ---" & L & g_Log, _
               vbExclamation, "Foundry AI - Download Failed"
        Exit Function
    End If

    Log "download", alias & " downloaded successfully"
    DownloadModel = True
    Exit Function

DownloadFailed:
    MsgBox "Could not start download." & L & L & _
           "Make sure 'foundry' is on your PATH." & L & L & _
           "Error: " & Err.Description, _
           vbExclamation, "Foundry AI - Download Failed"
End Function


'=== PUBLIC ACTIONS ===========================================================

Public Sub AI_Summarize()
    Dim txt As String : txt = GetSelection("summarize")
    If txt = "" Then Exit Sub
    If Not EnsureReady() Then Exit Sub
    Dim sys As String
    sys = "You are a professional writing assistant. Summarize the text concisely, "
    sys = sys & "preserving all key points. Return ONLY the summary, no preamble."
    Dim result As String : result = CallFoundry(sys, txt, "Summarizing...")
    If result <> "" Then ReplaceSelection result
End Sub

Public Sub AI_ComposeChapter()
    Dim txt As String : txt = GetSelection("compose from")
    If txt = "" Then Exit Sub
    If Not EnsureReady() Then Exit Sub
    Dim sys As String
    sys = "You are a professional technical writer. Expand the provided notes or outline "
    sys = sys & "into a well-structured, coherent chapter with clear paragraphs. "
    sys = sys & "Use professional language. Return ONLY the composed text."
    Dim result As String : result = CallFoundry(sys, txt, "Composing chapter...")
    If result <> "" Then ReplaceSelection result
End Sub

Public Sub AI_FixGrammar()
    Dim txt As String : txt = GetSelection("fix grammar in")
    If txt = "" Then Exit Sub
    If Not EnsureReady() Then Exit Sub
    Dim sys As String
    sys = "You are a meticulous grammar and style editor. Fix all grammar, punctuation, "
    sys = sys & "spelling, and syntax errors. Preserve the original meaning and tone exactly. "
    sys = sys & "Return ONLY the corrected text, nothing else."
    Dim result As String : result = CallFoundry(sys, txt, "Fixing grammar...")
    If result <> "" Then ReplaceSelection result
End Sub

Public Sub AI_ImproveText()
    Dim txt As String : txt = GetSelection("improve")
    If txt = "" Then Exit Sub
    If Not EnsureReady() Then Exit Sub
    Dim sys As String
    sys = "You are a professional editor. Rewrite the text to be clearer, more concise, "
    sys = sys & "and more engaging. Improve word choice, flow, and structure while "
    sys = sys & "preserving the original intent. Return ONLY the improved text."
    Dim result As String : result = CallFoundry(sys, txt, "Improving text...")
    If result <> "" Then ReplaceSelection result
End Sub

Public Sub AI_ExtendIdea()
    Dim txt As String : txt = GetSelection("extend")
    If txt = "" Then Exit Sub
    If Not EnsureReady() Then Exit Sub
    Dim sys As String
    sys = "You are a creative analytical writer. Expand on the provided idea with "
    sys = sys & "supporting details, examples, and deeper elaboration. "
    sys = sys & "Return ONLY the extension text to be appended after the selection."
    Dim result As String : result = CallFoundry(sys, txt, "Extending idea...")
    If result <> "" Then
        Selection.Collapse wdCollapseEnd
        Selection.TypeText vbCrLf & vbCrLf & result
    End If
End Sub


'=== CORE API =================================================================

Private Function CallFoundry(systemPrompt As String, userText As String, _
                              statusMsg As String) As String
    SetStatus statusMsg

    ' All variables declared at top - VBA rule
    Dim modelID   As String
    Dim url       As String
    Dim http      As Object
    Dim attempt   As Integer
    Dim bodies(2) As String
    Dim L         As String
    Dim diag      As String
    Dim connMsg   As String
    Dim sendOK    As Boolean

    ClearLog
    Log "start", statusMsg

    Log "model", "resolving model ID..."
    modelID = ResolveModelID(GetActiveAlias())
    Log "model", modelID

    url = GetBaseURL() & "/chat/completions"
    Log "url", url
    L = vbCrLf

    bodies(0) = MakeBody_Full(systemPrompt, userText, modelID)
    bodies(1) = MakeBody_NoSystem(systemPrompt, userText, modelID)
    bodies(2) = MakeBody_Bare(userText, modelID)

    Dim styles(2) As String
    styles(0) = "full (system+user+params)"
    styles(1) = "merged (user only+params)"
    styles(2) = "bare (user only)"

    For attempt = 0 To 2
        Log "attempt " & (attempt + 1) & "/3", styles(attempt)
        Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
        http.Open "POST", url, False
        http.SetRequestHeader "Content-Type", "application/json"
        http.SetRequestHeader "Accept", "application/json"
        ' Resolve=15s  Connect=30s  Send=60s  Receive=300s
        http.SetTimeouts 15000, 30000, 60000, 300000

        Log "send", "POST " & url & " (" & Len(bodies(attempt)) & " bytes)"
        sendOK = False
        On Error Resume Next
        http.Send bodies(attempt)
        sendOK = (Err.Number = 0)
        On Error GoTo 0

        If Not sendOK Then
            Log "timeout", "no response from server on attempt " & (attempt + 1)
            If attempt < 2 Then GoTo NextAttempt
            connMsg = "Foundry timed out - the model is probably still warming up." & L & L
            connMsg = connMsg & "Wait 20-30 seconds, then press Alt+1 again." & L & L
            connMsg = connMsg & "Or switch to a faster model (Alt+8):" & L
            connMsg = connMsg & "    foundry model run phi-3-mini-128k" & L & L
            connMsg = connMsg & "Model: " & modelID & L
            connMsg = connMsg & "URL  : " & url & L & L
            connMsg = connMsg & "--- Log ---" & L & g_Log
            MsgBox connMsg, vbExclamation, "Foundry AI - Warming Up"
            GoTo Cleanup
        End If

        Log "http", "status " & http.Status
        If http.Status = 200 Then
            Log "parse", "parsing response (" & Len(http.ResponseText) & " bytes)"
            Reg_Save "BodyStyle", CStr(attempt)
            CallFoundry = ParseContent(http.ResponseText)
            Log "done", "success"
            GoTo Cleanup
        End If

        If http.Status = 404 Then
            Log "error", "404 endpoint not found"
            MsgBox "API 404 - endpoint not found." & L & L & _
                   "URL: " & url & L & _
                   "Press Alt+9 to auto-detect the correct port." & L & L & _
                   "--- Log ---" & L & g_Log, _
                   vbExclamation, "Foundry AI - Wrong URL"
            GoTo Cleanup
        End If

        Log "fail", "HTTP " & http.Status & " on attempt " & (attempt + 1)
        If attempt < 2 Then GoTo NextAttempt

        diag = "All 3 request formats failed." & L & L
        diag = diag & "Model ID : " & modelID & L
        diag = diag & "URL      : " & url & L & L
        diag = diag & "Attempt 1:" & L & Left(bodies(0), 200) & L & L
        diag = diag & "Attempt 2:" & L & Left(bodies(1), 200) & L & L
        diag = diag & "Attempt 3:" & L & Left(bodies(2), 200) & L & L
        diag = diag & "Response : "
        diag = diag & IIf(Len(http.ResponseText) > 0, Left(http.ResponseText, 200), "(empty)") & L & L
        diag = diag & "--- Full log ---" & L & g_Log
        MsgBox diag, vbExclamation, "Foundry AI - Diagnostic"
        GoTo Cleanup

NextAttempt:
    Next attempt

Cleanup:
    ClearStatus
End Function



' Attempt 1: Full OpenAI-compatible body with system role
Private Function MakeBody_Full(sysPrompt As String, userContent As String, _
                                modelID As String) As String
    Dim j As String
    j = "{"
    j = j & """model"":""" & modelID & ""","
    j = j & """max_tokens"":" & MAX_TOKENS & ","
    j = j & """temperature"":" & JsonDouble(TEMPERATURE) & ","
    j = j & """messages"":["
    j = j & "{""role"":""system"",""content"":""" & JsonEscape(sysPrompt) & """},"
    j = j & "{""role"":""user"",""content"":""" & JsonEscape(userContent) & """}"
    j = j & "]}"
    MakeBody_Full = j
End Function

' Attempt 2: No system role — instruction merged into user message
Private Function MakeBody_NoSystem(sysPrompt As String, userContent As String, _
                                    modelID As String) As String
    Dim merged As String
    merged = sysPrompt & vbCrLf & vbCrLf & userContent
    Dim j As String
    j = "{"
    j = j & """model"":""" & modelID & ""","
    j = j & """max_tokens"":" & MAX_TOKENS & ","
    j = j & """temperature"":" & JsonDouble(TEMPERATURE) & ","
    j = j & """messages"":["
    j = j & "{""role"":""user"",""content"":""" & JsonEscape(merged) & """}"
    j = j & "]}"
    MakeBody_NoSystem = j
End Function

' Attempt 3: Bare minimum — just model + messages, no extra fields
Private Function MakeBody_Bare(userContent As String, modelID As String) As String
    Dim j As String
    j = "{"
    j = j & """model"":""" & modelID & ""","
    j = j & """messages"":["
    j = j & "{""role"":""user"",""content"":""" & JsonEscape(userContent) & """}"
    j = j & "]}"
    MakeBody_Bare = j
End Function


Private Function ParseContent(jsonText As String) As String
    Dim markers(2) As String
    markers(0) = """content"":"""
    markers(1) = """content"": """
    markers(2) = """content"" : """

    Dim pos As Long
    Dim i As Integer
    For i = 0 To 2
        pos = InStr(jsonText, markers(i))
        If pos > 0 Then
            pos = pos + Len(markers(i))
            Exit For
        End If
    Next i

    If pos = 0 Then
        ParseContent = "[Parse error] " & Left(jsonText, 300)
        Exit Function
    End If

    Dim result As String
    Dim c As String, nc As String
    Dim j As Long : j = pos
    Do While j <= Len(jsonText)
        c = Mid(jsonText, j, 1)
        If c = "\" Then
            nc = Mid(jsonText, j + 1, 1)
            Select Case nc
                Case """": result = result & """"  : j = j + 2
                Case "n":  result = result & vbCrLf : j = j + 2
                Case "r":  result = result & ""     : j = j + 2
                Case "t":  result = result & vbTab  : j = j + 2
                Case "\": result = result & "\"    : j = j + 2
                Case "/":  result = result & "/"    : j = j + 2
                Case "u":
                    ' \uXXXX Unicode escape - decode to native character
                    ' e.g. \u0142 = ł  \u0105 = ą  \u00F3 = ó
                    If j + 5 <= Len(jsonText) Then
                        Dim hex4 As String : hex4 = Mid(jsonText, j + 2, 4)
                        Dim codePoint As Long
                        On Error Resume Next
                        codePoint = CLng("&H" & hex4)
                        On Error GoTo 0
                        If codePoint > 0 Then
                            result = result & ChrW(codePoint)
                        Else
                            result = result & "\u" & hex4
                        End If
                        j = j + 6
                    Else
                        result = result & nc : j = j + 2
                    End If
                Case Else: result = result & nc : j = j + 2
            End Select
        ElseIf c = """" Then
            Exit Do
        Else
            result = result & c
            j = j + 1
        End If
    Loop

    ParseContent = Trim(result)
End Function


Private Function JsonEscape(s As String) As String
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, Chr(13) & Chr(10), "\n")
    s = Replace(s, Chr(13), "\n")
    s = Replace(s, Chr(10), "\n")
    s = Replace(s, Chr(9), "\t")
    JsonEscape = s
End Function


Private Function JsonDouble(v As Double) As String
    ' Always produces dot-decimal regardless of Windows locale (Polish, German, etc.)
    ' Uses Int() not CLng() — CLng rounds 0.7 to 1, Int(0.7) correctly gives 0
    Dim intPart  As String : intPart  = CStr(Int(v))
    Dim remainder As Long  : remainder = CLng((v - Int(v)) * 1000000)
    If remainder < 0 Then remainder = -remainder
    Dim fracPart As String : fracPart = CStr(remainder)
    Do While Len(fracPart) < 6 : fracPart = "0" & fracPart : Loop
    Do While Right(fracPart, 1) = "0" And Len(fracPart) > 1
        fracPart = Left(fracPart, Len(fracPart) - 1)
    Loop
    JsonDouble = intPart & "." & fracPart
End Function


'=== HELPERS ==================================================================

Private Function GetSelection(action As String) As String
    If Selection.Type <> wdSelectionNormal Then
        MsgBox "Select some text to " & action & ", then press the shortcut again." & _
               vbCrLf & vbCrLf & "Alt+0 shows the full keyboard reference.", _
               vbInformation, "Foundry AI - no selection"
        GetSelection = ""
        Exit Function
    End If
    Dim txt As String : txt = Trim(Selection.Text)
    If Len(txt) = 0 Then
        MsgBox "The selection is empty.", vbInformation, "Foundry AI"
        GetSelection = ""
        Exit Function
    End If
    GetSelection = txt
End Function

Private Sub ReplaceSelection(newText As String)
    If newText = "" Then Exit Sub
    Selection.TypeText newText
End Sub

' ---- Logging ---------------------------------------------------------------
' All stages write here. The status bar shows the latest line.
' The full log is shown in diagnostics.

Private Sub Log(stage As String, msg As String)
    Dim ts As String : ts = Format(Now, "hh:mm:ss")
    Dim line As String : line = "[" & ts & "] " & stage & ": " & msg
    If g_Log = "" Then
        g_Log = line
    Else
        g_Log = g_Log & vbCrLf & line
    End If
    Application.StatusBar = "  Foundry AI  " & stage & " > " & msg
    DoEvents
End Sub

Private Sub ClearLog()
    g_Log = ""
End Sub

Private Sub SetStatus(msg As String)
    Log "info", msg
End Sub

Private Sub ClearStatus()
    Application.StatusBar = False
End Sub
