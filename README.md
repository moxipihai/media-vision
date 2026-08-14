# media-vision

A [Claude Code](https://claude.com/claude-code) skill that turns screenshots, images, and PowerPoint decks into compact, structured text. It combines a **local OCR pass** (RapidOCR — runs entirely on your machine) with an optional **Qwen vision pass** (Qwen3.7-Plus) that interprets layout, charts, dialogs, and error messages. The primary Claude Code model is left unchanged.

It's designed for a text-only model to get reliable visual context: exact text extraction from OCR plus a structured visual interpretation from Qwen.

## What it does

- **Local OCR** — RapidOCR extracts text with confidence scores and bounding boxes. Works offline.
- **Vision interpretation** — Qwen3.7-Plus checks visual layout and explains charts, diagrams, dialogs, and error messages.
- **PowerPoint support** — `.pptx`/`.ppsx` text is extracted with the standard library and slides are rendered to images for OCR + vision; legacy `.ppt`/`.pps` are rendered via PowerPoint COM.
- **Cross-checking** — OCR and Qwen cross-check each other, so the OCR can correct the vision and vice versa.

## Installation

### 1. Install the skill

Copy `skill/media-vision` into your Claude Code skills directory:

```powershell
# Windows
New-Item -ItemType Junction -Path "$env:USERPROFILE\.claude\skills\media-vision" `
  -Target "<this-repo>\skill\media-vision"
```

Or copy the directory manually. On macOS/Linux, symlink `skill/media-vision` into `~/.claude/skills/media-vision`.

### 2. Install the OCR runtime

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "skill\media-vision\scripts\setup.ps1"
```

This installs `rapidocr` and `onnxruntime` into a local `.runtime/` directory (gitignored). Requires Python 3.10+.

### 3. Configure Qwen vision (optional)

The vision pass reads `DASHSCOPE_API_KEY`. Set it in a PowerShell window, then reopen Claude Code:

```powershell
[Environment]::SetEnvironmentVariable("DASHSCOPE_API_KEY", "YOUR_KEY", "User")
```

Keys from a non-default region (Singapore, US, dedicated workspaces, …) also need `DASHSCOPE_BASE_URL` set to the matching OpenAI-compatible API Host. See [skill/media-vision/references/troubleshooting.md](skill/media-vision/references/troubleshooting.md).

> Never paste your key into chat or into a command argument. The skill reads it from the environment.

## Usage

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "skill\media-vision\scripts\run.ps1" `
  -InputPath "C:\path\to\image.png" -Mode both -Prompt "准确抄录报错，并用中文解释原因"
```

- `-Mode both` (default) — OCR + vision, cross-checked.
- `-Mode ocr` — local OCR only, nothing leaves your machine.
- `-Mode vision` — vision only, for pure layout/diagram interpretation.
- `-Slides "1-8,12"` — limit which slides of a deck to process.

Or just attach an image to Claude Code and ask about it — the skill is invoked automatically.

## Repository layout

```
media-vision/
├─ README.md
├─ LICENSE
├─ tests/                      # pytest suite for the pure analysis functions
├─ .github/workflows/test.yml  # CI on Ubuntu + Windows
└─ skill/media-vision/
   ├─ SKILL.md                 # the skill definition
   ├─ agents/                  # sub-agent definition
   ├─ references/              # troubleshooting guide
   └─ scripts/                 # media_vision.py + PowerShell runners
```

## Development

```bash
python -m pip install pytest
python -m pytest
```

Tests cover the pure functions (slide-spec parsing, PPTX text extraction, report formatting, Qwen request building) and don't require the OCR runtime or a Qwen key.

## License

[MIT](LICENSE)
