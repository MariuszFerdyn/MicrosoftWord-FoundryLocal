# Microsoft Foundry Local with Microsoft Word  

**Version:** 4.3  
**Integrates:** Microsoft Foundry Local with Microsoft Word  
**Requirements:** Word 2016+, Windows 10/11, [Microsoft Foundry Local](https://github.com/microsoft/Foundry-Local)

---

## What It Does

Adds AI text actions to Word via keyboard shortcuts. All inference runs **locally** on your machine through Foundry Local — no cloud, no API keys, no internet required once models are downloaded.

---

## Keyboard Shortcuts

| Shortcut | Action | Behaviour |
|---|---|---|
| `Alt+0` | Help / Status | Shows running model, port, last log |
| `Alt+1` | Summarize | Condenses selected text to key points |
| `Alt+2` | Compose Chapter | Expands notes/outline into full prose |
| `Alt+3` | Fix Grammar | Corrects errors, preserves meaning |
| `Alt+4` | Improve Text | Clarifies, polishes, improves flow |
| `Alt+5` | Extend Idea | Appends elaboration after selection |
| `Alt+8` | Select Model | Switch active model |
| `Alt+9` | Configure Port | Auto-detect or set port manually |

For `Alt+1` through `Alt+5`: **select text first**, then press the shortcut.

---

## Installation

### 1. Install Foundry Local

```powershell
winget install Microsoft.FoundryLocal
foundry service init
foundry service status #Get the port for connecting to foundry local - every restart you must get this port
foundry model download deepseek-r1-7b
foundry model download deepseek-r1-14b  #Could be slow
foundry model download qwen2.5-coder-7b
foundry model download phi3-mini-128k
foundry model download phi-4
```

### 2. Import the macro into Word

1. Open Word
2. Press `Alt+F11` to open the VBA editor
3. In the **Project** pane on the left, click **Normal** (the top item)
4. Go to **File → Import File...**
5. Select `FoundryAI.bas`
6. Press `Ctrl+S` to save

> ⚠️ **Do not paste** the code manually — always use File → Import File.  
> Pasting causes a syntax error on the first `Attribute` line.

The correct project tree after import:
```
Normal
  └─ Modules
       └─ FoundryAI   ✅

Project (Dokument1)
  └─ Microsoft Word Objects
       └─ ThisDocument   (empty — correct)
```

### 3. Trust Center (if macros are blocked)

Word → File → Options → Trust Center → Trust Center Settings → Macro Settings  
Select: **Disable all macros with notification** (then click Enable when prompted)

Normal.dotm is a trusted location by default — no additional steps needed on standard installs.

---

## First Use

On a fresh install, just press `Alt+1` on any selected text. The macro handles everything automatically:

```
1. Scan for Foundry service  →  not found?  →  run: foundry service init
2. Detect port automatically →  save to registry
3. Check if model is cached  →  not cached?  →  ask to download
4. Check if model is running →  not running?  →  run: foundry model run <alias>
5. Wait for model ready      →  poll /v1/models every 3 seconds
6. Send request              →  replace selected text with result
```

No manual terminal commands required.

---

## Model Management

### Cached models (from `foundry cache ls`)

| Alias | Full Model ID | Size | Best for |
|---|---|---|---|
| `phi-3-mini-128k` | Phi-3-mini-128k-instruct-openvino-gpu:1 | ~2 GB | Default — fastest, 128k context |
| `phi-4` | phi-4-openvino-gpu:1 | ~9 GB | Balanced quality |
| `deepseek-r1-7b` | DeepSeek-R1-Distill-Qwen-7B-openvino-gpu:1 | ~5 GB | Good quality, fast |
| `deepseek-r1-14b` | DeepSeek-R1-Distill-Qwen-14B-openvino-gpu:1 | ~9 GB | Best quality, slow |
| `qwen2.5-coder-7b` | qwen2.5-coder-7b-instruct-openvino-gpu:2 | ~5 GB | Technical / code |

**Default model:** `phi-3-mini-128k`

### Download a model manually

```powershell
foundry model download phi-3-mini-128k
foundry model download phi-4
foundry model download deepseek-r1-7b
```

### Switch model

Press `Alt+8` — select from the menu. The next `Alt+1–5` press will automatically unload the current model and load the selected one.

Only one model runs at a time. Foundry unloads the previous model automatically when you run a new one.

---

## Settings Storage

All settings are saved to the Windows Registry — they persist across Word sessions and reboots.

```
HKCU\Software\VB and VBA Program Settings\FoundryAI\Config
  Port       = 51512        (auto-detected, updated automatically)
  Alias      = phi-3-mini-128k  (selected via Alt+8)
  BodyStyle  = 0            (request format that worked, auto-detected)
```

To reset all settings:

```powershell
reg delete "HKCU\Software\VB and VBA Program Settings\FoundryAI" /f
```

---

## How the API Works

Foundry Local exposes an OpenAI-compatible REST API. The macro uses:

| Endpoint | Used for |
|---|---|
| `GET /v1/models` | Port detection, model ID resolution, running model check |
| `POST /v1/chat/completions` | All AI text actions |

**Base URL:** `http://127.0.0.1:{port}/v1`

> **Important:** The CLI uses short aliases (`phi-4`) but the API requires full model IDs (`phi-4-openvino-gpu:1`). The macro resolves this automatically by querying `/v1/models` before every request.

### Request format fallback

The macro tries 3 request formats automatically, from most to least complex, stopping at the first that succeeds:

1. `system` role + `user` role + `max_tokens` + `temperature`
2. Merged into single `user` message + `max_tokens` + `temperature`
3. Bare minimum — `user` message only

The working format is saved to registry (`BodyStyle`) and reused.

---

## Locale Safety

The macro is safe on Polish, German, French, and any other Windows locale.  
JSON always uses `.` as decimal separator regardless of regional settings — handled via integer arithmetic in `JsonDouble()`, not `Format()`.

Polish characters (`ą ę ó ł ż ź ć ń ś`) are decoded correctly from JSON `\uXXXX` escapes using `ChrW()`.

---

## Timeouts

| Phase | Timeout |
|---|---|
| DNS resolve | 15 seconds |
| TCP connect | 30 seconds |
| Send request | 60 seconds |
| Receive response | 300 seconds (5 min) |

On first inference after model load, the model may need 30–60 seconds to warm up. Subsequent requests are fast.

---

## Live Logging

Every operation writes timestamped entries visible in two places:

- **Status bar** (bottom of Word window) — updates live at each stage
- **Alt+0 Help screen** — shows full log from the last operation

Example log output:
```
[09:14:01] ready: checking service...
[09:14:01] port: saved=51512 - verifying...
[09:14:01] model: querying running model...
[09:14:02] model: phi-3-mini-128k-instruct-openvino-gpu:1 is running
[09:14:02] start: Summarizing...
[09:14:02] model: resolving model ID...
[09:14:02] model: phi-3-mini-128k-instruct-openvino-gpu:1
[09:14:02] url: http://127.0.0.1:51512/v1/chat/completions
[09:14:02] attempt 1/3: full (system+user+params)
[09:14:02] send: POST http://... (1204 bytes)
[09:14:09] http: status 200
[09:14:09] parse: parsing response (892 bytes)
[09:14:09] done: success
```

---

## Startup Behaviour

The macro registers all shortcuts automatically when Word starts (`AutoExec`).  
The `Alt+0` status screen appears 2 seconds after startup (deferred via `Application.OnTime` so Word finishes loading the document first).

---

## Troubleshooting

### Macro doesn't run at all
- Check Trust Center: macros must be enabled
- Verify the module is in **Normal** → Modules → FoundryAI (not in the document project)

### `Alt+1` hangs or times out
- The model is warming up — wait 30 seconds and try again
- Switch to a faster model: `Alt+8` → select `phi-3-mini-128k`

### Garbled Polish characters (`\u0142` visible)
- This was a bug fixed in v4.3 — reimport the latest `FoundryAI.bas`

### Temperature / JSON error (error 500)
- Fixed in v3.3+ via locale-safe `JsonDouble()` — reimport the latest file

### Port keeps changing
- Foundry assigns a random port on each `foundry service init`
- Press `Alt+9` → `0` to auto-detect and save the new port
- Or the macro auto-detects it on the next `Alt+1` press

### "Variable not defined" compile error
- Module-level variable was misplaced — reimport the latest `FoundryAI.bas`

### "Duplicate declaration" compile error  
- `Dim` inside a `For` loop — reimport the latest `FoundryAI.bas`

---

## Architecture Summary

```
AutoExec (Word start)
  └─ Register Alt+0..5, Alt+8, Alt+9
  └─ OnTime +2s → AI_Help popup

Alt+1..5 pressed
  └─ GetSelection()        — validate text is selected
  └─ EnsureReady()
       ├─ TestPort()       — check saved port responds
       │    └─ fail → AutoDetectPort() → scan 51512-51520, 5000, 8080, 8000
       │              └─ fail → WScript.Shell: foundry service init (sync)
       │                        wait 4s → re-scan
       └─ GetFirstRunningModelID()  — GET /v1/models
            └─ none → LaunchModel(alias)
                  ├─ IsModelCached()   — foundry cache ls (sync)
                  │    └─ not cached → DownloadModel()
                  │                    foundry model download (sync, asks first)
                  └─ Shell: foundry model run (async)
                    poll /v1/models every 3s, up to 90s
  └─ CallFoundry()
       └─ ResolveModelID() — GET /v1/models → real model ID
       └─ Try body format 0,1,2 until HTTP 200
       └─ ParseContent()   — decode JSON + \uXXXX Unicode escapes
       └─ ReplaceSelection() / TypeText()
```

---

## Files

| File | Description |
|---|---|
| `FoundryAI.bas` | The macro — import this into Word VBA |
| `FoundryAI_README.md` | This documentation |
