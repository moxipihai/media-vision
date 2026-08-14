# Troubleshooting

Load this file only when setup, rendering, or Qwen calls fail.

## Missing API key

The visual pass requires `DASHSCOPE_API_KEY`. Never ask the user to paste the key into chat. Ask them to set it in a PowerShell window and then reopen Claude Code:

```powershell
[Environment]::SetEnvironmentVariable("DASHSCOPE_API_KEY", "YOUR_KEY", "User")
```

For the current PowerShell session only:

```powershell
$env:DASHSCOPE_API_KEY = "YOUR_KEY"
```

## Endpoint mismatch

The default Beijing endpoint is:

```text
https://dashscope.aliyuncs.com/compatible-mode/v1
```

Keys from Singapore, the US, Token Plan, Coding Plan, trial environments, or dedicated workspaces require their matching API Host. Set that full OpenAI-compatible base URL in `DASHSCOPE_BASE_URL`.

## OCR runtime failure

Rerun setup with a known Python executable:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "<skill-dir>\scripts\setup.ps1" -Python "C:\path\to\python.exe" -Force
```

Python 3.10 or later is recommended. The runtime is isolated under `<skill-dir>\.runtime`; it does not install packages globally.

## PowerPoint rendering failure

PPT/PPTX rendering uses the locally installed Microsoft PowerPoint COM server. Confirm Microsoft PowerPoint desktop is installed, close modal Office dialogs, and retry. Image OCR does not require PowerPoint.

## Privacy

`ocr` mode is fully local. `both` and `vision` encode rendered images locally and send them to the configured Alibaba Cloud Model Studio endpoint. The API key is sent only in the HTTPS Authorization header and is never written into reports.
