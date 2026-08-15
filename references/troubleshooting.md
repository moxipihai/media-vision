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

The runner strips surrounding whitespace, requires the key to start with `sk-`, and rejects embedded whitespace or non-ASCII characters. Validation errors never include the key value.

## Endpoint mismatch

The default Beijing endpoint is:

```text
https://dashscope.aliyuncs.com/compatible-mode/v1
```

Keys from Singapore, the US, Token Plan, Coding Plan, trial environments, or dedicated workspaces require their matching API Host. Set that full OpenAI-compatible base URL in `DASHSCOPE_BASE_URL`.

Only HTTPS endpoints are accepted. User information, passwords, query strings, and fragments are rejected so credentials cannot be sent to an unsafe or ambiguous URL.

## OCR runtime failure

Rerun setup with a known Python executable:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "<skill-dir>\scripts\setup.ps1" -Python "C:\path\to\python.exe" -Force
```

Python 3.10 or later is recommended. The runtime is isolated under `<skill-dir>\.runtime`; it does not install packages globally.

## PowerPoint rendering failure

PPT/PPTX rendering uses the locally installed Microsoft PowerPoint COM server. Confirm Microsoft PowerPoint desktop is installed, close modal Office dialogs, and retry. The renderer disables VBA macros and interactive alerts before opening the presentation in read-only, hidden-window mode. Image OCR does not require PowerPoint.

## Rate limit, timeout, or transient server error

The runner automatically retries HTTP `429`, `500`, `502`, and `503` twice. A valid `Retry-After` header is respected (up to 60 seconds); otherwise it uses exponential backoff. A failed visual batch does not discard local OCR output.

For large images, lower the request size or give the provider more time:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "<skill-dir>\scripts\run.ps1" `
  -InputPath "C:\path\to\deck.pptx" -Mode both `
  -BatchSize 4 -MaxRequestBytes 15000000 -Timeout 300 -Retries 3
```

`-MaxTokens` controls the visual response budget; the default is `4096`. If errors persist, verify the provider's quota and wait before retrying manually. Do not raise the batch limit to work around a `413` or payload-size error.

## Privacy

`ocr` mode is fully local. `both` and `vision` encode rendered images locally and send them to the configured Alibaba Cloud Model Studio endpoint. The API key is sent only in the HTTPS Authorization header and is never written into reports. Reports show only the input file name by default; use `-IncludeSourcePath` only when the absolute path is required.
