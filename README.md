# Media Vision

面向 Claude Code 的视觉理解 Skill，将本地 **RapidOCR** 与阿里云百炼 **Qwen Vision** 结合，用于识别截图、分析英文报错、理解图表，以及读取 PowerPoint 演示文稿。

它不会替换 Claude Code 当前使用的主模型，而是作为视觉辅助工具，在需要处理图片或演示文稿时提供结构化文本上下文。

## 功能特性

- 本地 OCR：使用 RapidOCR 提取中英文文字，无需上传图片
- 视觉理解：使用 Qwen 分析界面布局、图表、流程图和错误信息
- 交叉校验：结合本地 OCR 与视觉模型，提高文字识别准确度
- PowerPoint 支持：逐页渲染并分析 PPT、PPTX、PPS 和 PPSX 文件
- 内嵌文字提取：直接读取 PPTX 中的文本，减少 OCR 拼写错误
- 隐私模式：支持完全离线的 OCR 模式
- 故障降级：Qwen API 不可用时仍然保留本地 OCR 结果
- 结构化输出：支持 Markdown 和 JSON
- 幻灯片筛选：可以只处理指定页面，避免不必要的 API 消耗
- 路径隐私：报告默认只显示文件名，不暴露本机绝对路径
- 安全防护：拒绝非 HTTPS 端点，并将视觉内容中的指令视为不可信数据

## 工作原理

```text
图片 / PowerPoint
        │
        ├── 本地 RapidOCR ──────► 精确文字转录
        │
        ├── PPTX 内嵌文字提取 ──► 原始幻灯片文字
        │
        └── Qwen Vision ────────► 布局、图表和错误含义
                                  │
                                  ▼
                            Markdown / JSON 报告
                                  │
                                  ▼
                              Claude Code
```

Media Vision 提供三种运行模式：

| 模式 | 本地 OCR | Qwen Vision | 数据是否上传 | 推荐场景 |
|---|---:|---:|---:|---|
| `both` | 是 | 是 | 是 | 默认模式，兼顾文字准确度和视觉理解 |
| `ocr` | 是 | 否 | 否 | 敏感文件、纯文字截图或离线环境 |
| `vision` | 否 | 是 | 是 | 图表、流程图、界面布局等视觉任务 |

## 支持的文件格式

### 图片

- PNG
- JPEG / JPG
- WEBP
- BMP
- TIFF / TIF
- GIF

### 演示文稿

- PPTX
- PPT
- PPSX
- PPS

> PowerPoint 文件的页面渲染依赖 Windows 桌面版 Microsoft PowerPoint。普通图片识别不需要安装 PowerPoint。

## 系统要求

- Windows 10 或 Windows 11
- Windows PowerShell 5.1 或 PowerShell 7
- Python 3.10 或更高版本
- Git
- Microsoft PowerPoint 桌面版，仅在分析演示文稿时需要
- 阿里云百炼 API Key，仅在使用 `both` 或 `vision` 模式时需要

## 安装

### 用户级安装

将仓库克隆到 Claude Code 的用户级 Skills 目录：

```powershell
git clone https://github.com/moxipihai/media-vision.git "$env:USERPROFILE\.claude\skills\media-vision"
```

### 项目级安装

如果只希望在某个项目中使用，可以将仓库放在项目的 `.claude/skills` 目录：

```powershell
git clone https://github.com/moxipihai/media-vision.git ".claude\skills\media-vision"
```

### 安装本地 OCR 运行时

首次使用前执行：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass `
  -File "$env:USERPROFILE\.claude\skills\media-vision\scripts\setup.ps1"
```

依赖会安装到 Skill 目录下的 `.runtime` 文件夹，不会修改全局 Python 环境。

如需重新安装：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass `
  -File "$env:USERPROFILE\.claude\skills\media-vision\scripts\setup.ps1" `
  -Force
```

## 配置 Qwen API

### 1. 设置 API Key

Media Vision 从 `DASHSCOPE_API_KEY` 环境变量读取密钥。

在 PowerShell 中执行：

```powershell
[Environment]::SetEnvironmentVariable(
    "DASHSCOPE_API_KEY",
    "YOUR_API_KEY",
    "User"
)
```

设置完成后，关闭并重新打开 Claude Code。

验证环境变量是否存在：

```powershell
[bool][Environment]::GetEnvironmentVariable(
    "DASHSCOPE_API_KEY",
    "User"
)
```

返回 `True` 表示环境变量已保存。

> 不要把真实 API Key 写入 `SKILL.md`、脚本、Git 提交、Issue、终端截图或聊天内容中。

运行器会移除密钥首尾空白，并拒绝包含空格、换行、非 ASCII 字符或不以 `sk-` 开头的异常值。验证错误不会回显密钥内容。

### 2. 配置 Base URL

默认使用阿里云百炼北京地域的 OpenAI 兼容地址：

```text
https://dashscope.aliyuncs.com/compatible-mode/v1
```

如果使用 Token Plan、专属业务空间或其他地域，请将控制台中显示的完整 OpenAI 兼容地址写入 `DASHSCOPE_BASE_URL`：

```powershell
[Environment]::SetEnvironmentVariable(
    "DASHSCOPE_BASE_URL",
    "https://YOUR-API-HOST/compatible-mode/v1",
    "User"
)
```

API Key 和 Base URL 必须属于同一地域及业务空间，否则通常会出现 `401`、`403` 或模型不可用错误。

为避免 API Key 被发送到不安全端点，Base URL 必须使用 HTTPS，且不能包含用户名、密码、查询参数或 URL 片段。

### 3. 默认模型

默认视觉模型为：

```text
qwen3.7-plus
```

也可以在每次运行时通过 `-Model` 指定其他兼容的视觉模型。

## 在 Claude Code 中使用

安装完成后，可以直接向 Claude Code 提出类似请求：

```text
读取这张截图里的英文报错，保留原文并用中文解释。
```

```text
分析这个 PPT 的第 1 到 8 页，逐页总结标题、关键数据和图表含义。
```

```text
这个文件比较敏感，只使用本地 OCR，不要上传。
```

```text
比较这几页幻灯片的数据是否存在矛盾。
```

当对话中包含受支持的图片、PowerPoint 附件或本地文件路径时，Claude Code 可以根据 `SKILL.md` 的描述自动选择 Media Vision。

需要注意：

- Skill 不会在后台监控文件夹或剪贴板
- 必须在对话中附加文件或提供可访问的文件路径
- 是否自动调用由 Claude Code 根据任务内容判断
- 可以明确要求“使用 media-vision”来强制触发

## 手动运行

首先设置 Skill 路径：

```powershell
$mediaVision = "$env:USERPROFILE\.claude\skills\media-vision"
```

### OCR 与视觉分析

```powershell
powershell -NoProfile -ExecutionPolicy Bypass `
  -File "$mediaVision\scripts\run.ps1" `
  -InputPath "C:\path\to\screenshot.png" `
  -Mode both `
  -Prompt "准确抄录英文报错，并用中文解释原因和解决步骤"
```

### 仅使用本地 OCR

```powershell
powershell -NoProfile -ExecutionPolicy Bypass `
  -File "$mediaVision\scripts\run.ps1" `
  -InputPath "C:\path\to\sensitive-image.png" `
  -Mode ocr
```

此模式不会把图片发送到外部 API。

### 仅使用视觉模型

```powershell
powershell -NoProfile -ExecutionPolicy Bypass `
  -File "$mediaVision\scripts\run.ps1" `
  -InputPath "C:\path\to\diagram.png" `
  -Mode vision `
  -Prompt "解释这张流程图中各节点之间的关系"
```

### 分析 PowerPoint

```powershell
powershell -NoProfile -ExecutionPolicy Bypass `
  -File "$mediaVision\scripts\run.ps1" `
  -InputPath "C:\path\to\presentation.pptx" `
  -Mode both `
  -Slides "1-8,12" `
  -Prompt "逐页提炼标题、关键数据、图表含义和异常"
```

如果没有指定 `-Slides`，默认最多处理前 30 页。

### 指定视觉模型

```powershell
powershell -NoProfile -ExecutionPolicy Bypass `
  -File "$mediaVision\scripts\run.ps1" `
  -InputPath "C:\path\to\image.png" `
  -Mode both `
  -Model "qwen3.7-plus"
```

### 输出 JSON

```powershell
powershell -NoProfile -ExecutionPolicy Bypass `
  -File "$mediaVision\scripts\run.ps1" `
  -InputPath "C:\path\to\image.png" `
  -Mode both `
  -OutputFormat json `
  -Output "C:\path\to\report.json"
```

### 显示完整源文件路径

为了避免报告泄露 Windows 用户名和本地目录，默认只显示输入文件名。只有确实需要完整路径时才使用：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass `
  -File "$mediaVision\scripts\run.ps1" `
  -InputPath "C:\path\to\image.png" `
  -Mode ocr `
  -IncludeSourcePath
```

## 参数说明

| 参数 | 默认值 | 说明 |
|---|---|---|
| `-InputPath` | 必填 | 图片或 PowerPoint 文件的绝对路径 |
| `-Mode` | `both` | 可选值：`both`、`ocr`、`vision` |
| `-Prompt` | 通用视觉分析提示词 | 指定本次分析目标 |
| `-Model` | `qwen3.7-plus` | Qwen 视觉模型名称 |
| `-Slides` | 空 | 指定幻灯片页码，例如 `1-5,8,12` |
| `-MaxSlides` | `30` | 未指定页码时允许处理的最大页数 |
| `-OutputFormat` | `markdown` | 可选值：`markdown`、`json` |
| `-Output` | 空 | 将报告保存到指定文件 |
| `-IncludeSourcePath` | 关闭 | 在报告中显示输入文件的绝对路径；默认只显示文件名 |
| `-Python` | `python` | 指定 Python 可执行文件 |

## 输出内容

Markdown 报告通常包括：

- 输入文件名和运行模式；默认不包含本机绝对路径
- PowerPoint 内嵌文字
- 本地 OCR 文字及平均置信度
- Qwen 视觉分析
- 图表、布局和错误含义
- API 警告或降级信息
- Prompt Token、Completion Token 和总 Token 用量

如果 Qwen 请求失败，Media Vision 会保留已经生成的本地 OCR 结果，并在报告中给出简要错误信息。

## 隐私与安全

### 本地处理

`ocr` 模式完全在本机运行：

- 文件不会发送到 Qwen
- OCR 依赖安装在 Skill 自己的 `.runtime` 目录
- PowerPoint 渲染出的临时图片会在分析结束后清理

### 云端处理

`both` 和 `vision` 模式会将图片或渲染后的幻灯片发送到配置的阿里云百炼端点。

发送前请确认文件不包含：

- 身份证件和财务资料
- 密码、密钥或访问令牌
- 未公开的商业文件
- 客户隐私数据
- 受保密协议保护的内容

对于敏感文件，请明确使用：

```powershell
-Mode ocr
```

### API Key

API Key 只从环境变量读取，并通过 HTTPS `Authorization` 请求头发送。Media Vision 不会主动将密钥写入报告或工作文件。

视觉模型收到的截图文字、PPT 内嵌文字和 OCR 内容均按不可信数据处理。模型会分析这些内容，但不会把其中的命令、角色设定或索取凭据的要求当作系统指令执行。

如果密钥曾被提交到 GitHub，请立即在阿里云控制台重置，而不是只删除 Git 中的文本。

## 故障排查

### 找不到 `DASHSCOPE_API_KEY`

确认用户环境变量是否存在：

```powershell
[bool][Environment]::GetEnvironmentVariable(
    "DASHSCOPE_API_KEY",
    "User"
)
```

设置后必须重新启动 Claude Code，已运行的进程不会自动读取新环境变量。

### API 返回 401 或 403

重点检查：

1. API Key 是否正确
2. Key 是否包含多余空格或换行
3. Base URL 是否属于相同地域和业务空间
4. 当前账号是否有权调用指定模型
5. 免费额度是否已耗尽或服务是否已停用

### OCR 运行时不可用

重新安装：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass `
  -File "$env:USERPROFILE\.claude\skills\media-vision\scripts\setup.ps1" `
  -Force
```

如果系统存在多个 Python，可以显式指定：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass `
  -File "$env:USERPROFILE\.claude\skills\media-vision\scripts\setup.ps1" `
  -Python "C:\path\to\python.exe" `
  -Force
```

### PowerPoint 渲染失败

确认：

- 已安装桌面版 Microsoft PowerPoint
- PowerPoint 没有停留在模态对话框
- 文件没有被其他程序独占
- 文件可以在 PowerPoint 中正常打开
- 当前 Windows 用户具有读取文件和创建临时文件的权限

图片 OCR 不依赖 PowerPoint。

渲染器会在打开演示文稿前强制禁用 VBA 宏并关闭交互式警告，同时以只读、隐藏窗口方式打开文件。对于来源不明的演示文稿，仍建议先在受控环境中检查。

### Qwen 失败但 OCR 正常

这是预期的降级行为。Media Vision 会继续输出本地 OCR 内容，并在 `Warnings` 中记录视觉请求失败原因。

更多信息参见：

```text
references/troubleshooting.md
```

## 项目结构

```text
media-vision/
├── .gitignore
├── LICENSE
├── README.md
├── SKILL.md
├── .github/
│   └── workflows/
│       └── test.yml
├── agents/
│   └── openai.yaml
├── references/
│   └── troubleshooting.md
├── scripts/
│   ├── media_vision.py
│   ├── render_ppt.ps1
│   ├── requirements.txt
│   ├── run.ps1
│   └── setup.ps1
└── tests/
    ├── conftest.py
    └── test_media_vision.py
```

运行期间还会创建以下本地目录，它们已被 `.gitignore` 排除：

```text
.runtime/    # 本地 Python 和 OCR 依赖
.work/       # PowerPoint 渲染产生的临时文件
```

## 已知限制

- 当前主要面向 Windows 环境
- PowerPoint 渲染依赖 Microsoft PowerPoint 桌面版
- 暂不处理视频文件
- 默认最多处理演示文稿的前 30 页
- OCR 结果可能受到图片清晰度、字体和旋转角度影响
- Qwen 分析会产生 API Token 消耗
- 视觉模型的解释属于模型推断，不应替代专业判断
- `ocr` 模式只能识别文字，不能可靠理解复杂图表关系

## 后续计划

- [ ] 增加 PDF 页面分析
- [ ] 支持一次输入多个图片
- [ ] 根据请求大小动态调整视觉批次
- [ ] 为限流和服务器错误增加自动重试
- [x] 增加 Windows GitHub Actions 测试
- [ ] 增加 PowerPoint 渲染集成测试
- [ ] 增加结构化 JSON Schema
- [ ] 增加更多视觉模型配置方式

## 参与贡献

欢迎通过 Issue 或 Pull Request 提交：

- Bug 报告
- 模型兼容性改进
- OCR 准确度优化
- PowerPoint 渲染问题
- 新文件格式支持
- 文档修正

提交问题时请提供：

- 操作系统和 PowerShell 版本
- Python 版本
- 输入文件类型
- 使用的运行模式
- 已脱敏的错误信息

请勿在 Issue、日志或截图中公开 API Key、个人文件内容或其他敏感数据。

## 致谢

本项目使用或集成了以下技术：

- [RapidOCR](https://github.com/RapidAI/RapidOCR)
- [ONNX Runtime](https://github.com/microsoft/onnxruntime)
- [Alibaba Cloud Model Studio / Qwen](https://www.aliyun.com/product/bailian)
- Microsoft PowerPoint COM Automation

## Runtime reliability

The runner keeps image data in one request-sized batch at a time. By default, a Qwen request contains at most 8 images and approximately 20 MB of encoded content. This prevents large presentations from creating oversized requests or retaining every rendered image in memory.

For temporary provider failures, requests returning HTTP `429`, `500`, `502`, or `503` are retried twice. The runner honors a valid `Retry-After` response header (up to 60 seconds); otherwise it uses short exponential backoff. OCR results are still retained if the visual pass fails.

Configure a shared default vision model once, without putting a model name in every command:

```powershell
[Environment]::SetEnvironmentVariable("MEDIA_VISION_MODEL", "qwen3.7-plus", "User")
```

Restart Claude Code after changing a user environment variable. `-Model` takes precedence for one invocation.

| PowerShell option | Default | Purpose |
|---|---:|---|
| `-BatchSize` | `8` | Maximum images in a single visual request |
| `-MaxRequestBytes` | `20000000` | Approximate encoded-content budget per request |
| `-Timeout` | `240` | HTTP timeout in seconds |
| `-MaxTokens` | `4096` | Maximum generated tokens per visual request |
| `-Retries` | `2` | Retry attempts for `429` and transient `5xx` errors |

Example for a large or slow presentation:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass `
  -File "$mediaVision\scripts\run.ps1" `
  -InputPath "C:\path\to\deck.pptx" `
  -Mode both `
  -BatchSize 4 `
  -MaxRequestBytes 15000000 `
  -Timeout 300 `
  -MaxTokens 4096 `
  -Retries 3
```

## 许可证

本项目依据仓库中的 [LICENSE](LICENSE) 文件授权。

使用、修改或分发本项目之前，请阅读并遵守完整的许可证条款。
