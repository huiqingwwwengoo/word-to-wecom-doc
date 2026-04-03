# word-to-wecom-doc

**Import local Word / Excel / PPT files into WeCom Docs with perfect formatting — fully automated, no GUI required.**

[中文说明](#中文说明) · [How It Works](#how-it-works) · [Quick Start](#quick-start) · [Innovation](#innovation) · [Use Cases](#use-cases)

---

## The Problem

[WeCom Docs](https://doc.weixin.qq.com/) renders its editor on an **HTML Canvas**, which means there are no accessible DOM text nodes. Traditional automation approaches — simulating keyboard input via Playwright/Puppeteer — run into serious issues:

| Approach | Problem |
|----------|---------|
| Simulated keyboard typing | Chinese characters garbled by IME interference |
| Markdown paste | WeCom's parser misinterprets formatting, producing broken lists and headings |
| Direct DOM manipulation | Impossible — Canvas has no editable DOM nodes |
| Clipboard paste | Complex formatting (tables, colors, fonts) is lost |

**Result:** No reliable way to programmatically publish richly formatted documents to WeCom Docs — until now.

## Innovation

This project takes a fundamentally different approach with **three key innovations**:

### 1. 🔄 Native Import Instead of Keyboard Simulation

Instead of fighting the Canvas renderer, we leverage **WeCom's own built-in import functionality**. The file goes through WeCom's native format conversion engine, which perfectly preserves:

- Heading hierarchy (H1–H6)
- Table styles, borders, and cell colors
- Font formatting (bold, italic, colors, sizes)
- Images and embedded objects
- Page layout and spacing

**Format fidelity far exceeds any Markdown-based approach.**

### 2. 🖥️ Bypassing the System File Dialog

The "Import" button in WeCom Docs triggers a **native OS file picker dialog** — a blocker for headless automation on servers without a desktop environment.

Our solution: Use Playwright's `set_input_files()` API to **directly inject the file** into the hidden `<input type="file">` element, completely bypassing the system dialog. This enables:

- ✅ Headless Linux servers (no X11/Wayland needed for the upload itself)
- ✅ CI/CD pipelines
- ✅ Docker containers
- ✅ Cloud development environments (like AnyDev)

### 3. 🚀 End-to-End Automation

The entire pipeline is automated in a single command:

```
Local file → Playwright opens WeCom → Clicks "Import" → Injects file → Waits for conversion → Returns document URL
```

No manual steps. The script outputs a shareable URL that teammates can immediately access.

## How It Works

```
┌─────────────────────────────────────────────────────────┐
│                    import_to_wecom.py                    │
├─────────────────────────────────────────────────────────┤
│                                                         │
│  1. Launch headless Chromium via Playwright              │
│  2. Load WeCom cookies for authentication               │
│  3. Navigate to https://doc.weixin.qq.com/              │
│  4. Click the "Import" (导入) button                     │
│  5. Use set_input_files() on hidden <input type="file"> │
│     ↳ Bypasses OS file dialog completely                │
│  6. Wait for WeCom's backend format conversion          │
│  7. Capture and return the new document URL             │
│                                                         │
└─────────────────────────────────────────────────────────┘
```

## Supported Formats

| Format | Extensions | Imported As |
|--------|-----------|-------------|
| Word | `.docx`, `.doc` | WeCom Online Document |
| Excel | `.xlsx`, `.xls`, `.csv` | WeCom Online Spreadsheet |
| PowerPoint | `.pptx`, `.ppt` | WeCom Online Presentation |
| Plain Text | `.txt` | WeCom Online Document |
| PDF | `.pdf` | WeCom Online Document |
| Mind Map | `.xmind` | WeCom Mind Map |
| Visio | `.vsd`, `.vsdx` | WeCom Flowchart |

## Quick Start

### Prerequisites

```bash
# Python dependencies
pip install playwright
playwright install chromium

# Linux headless environment (optional, for xvfb wrapper)
# Ubuntu/Debian:
apt install -y xvfb xclip
# CentOS/RHEL:
dnf install -y xorg-x11-server-Xvfb xclip
```

### Cookie Setup

The script needs WeCom login cookies for authentication:

1. Open `https://doc.weixin.qq.com/` in your browser (logged in)
2. Open DevTools (F12) → **Network** tab
3. Right-click any request → **Copy as cURL**
4. Parse the cookies and save to `~/.wecom-doc-cookies.json`

See [Cookie Setup Guide](references/cookie_setup.md) for detailed instructions.

### Usage

```bash
# Basic usage
python3 scripts/import_to_wecom.py --file report.docx

# With xvfb (headless Linux)
xvfb-run -a python3 scripts/import_to_wecom.py --file report.docx

# Custom cookie file
python3 scripts/import_to_wecom.py --file report.docx --cookie-file /path/to/cookies.json

# Extended timeout for large files
python3 scripts/import_to_wecom.py --file big_report.docx --timeout 120
```

The script outputs the new document URL to **stdout** on success.

### Exit Codes

| Code | Meaning |
|------|---------|
| 0 | Success (URL printed to stdout) |
| 1 | Argument error / file not found / missing dependency |
| 2 | Cookie expired — need to re-authenticate |
| 3 | Import failed (timeout / unsupported format) |

## Use Cases

### 📋 Automated Report Publishing
Generate weekly reports, data analysis documents, or project status updates programmatically (e.g., with `python-docx`), then publish them to WeCom Docs with one command. Team members get a link to a fully formatted, collaborative document.

### 📝 Requirement Document Workflow
Create structured requirement documents or test plans with proper headings, tables, and color coding, then push them directly to WeCom for team review and collaboration.

### 🤖 AI-Powered Document Generation
Integrate with AI assistants (like [Knot](https://knot.woa.com)) to generate richly formatted documents from natural language instructions and automatically publish them to WeCom Docs — a complete "prompt → formatted document → shared link" pipeline.

### 🔄 CI/CD Documentation Pipeline
Automatically generate and publish release notes, API documentation, or changelog documents as part of your CI/CD pipeline.

## Project Structure

```
word-to-wecom-doc/
├── README.md                    # This file
├── LICENSE                      # MIT License
├── requirements.txt             # Python dependencies
├── scripts/
│   └── import_to_wecom.py      # Core import script
└── references/
    └── cookie_setup.md          # Cookie configuration guide
```

## Limitations

- **WeCom account required**: This tool is designed for [WeCom (企业微信)](https://work.weixin.qq.com/) users. You need a valid WeCom account with access to WeCom Docs.
- **Cookie-based auth**: Authentication relies on browser cookies, which expire every 7–30 days and need manual refresh.
- **WeCom-specific DOM**: The button selectors and page structure are specific to WeCom Docs and may break if WeCom updates their frontend.

## Contributing

Issues and PRs are welcome! If you've adapted this approach for other platforms (Feishu, Notion, Google Docs, etc.), feel free to share.

## License

[MIT](LICENSE)

---

## 中文说明

### 解决什么问题

企微文档基于 Canvas 渲染，没有可操作的 DOM 文本节点。传统的「模拟键盘输入」自动化方案会遇到：

- **中文乱码**：输入法干扰导致字符错乱
- **Markdown 格式错乱**：企微的解析器会将内容错误渲染为列表格式
- **复杂格式丢失**：表格样式、颜色高亮、字体等无法通过键盘模拟实现

### 创新点

1. **原生导入替代键盘模拟** — 利用企微自身的格式转换引擎，格式保真度远超 Markdown 转写方案
2. **绕过系统文件对话框** — 通过 Playwright 的 `set_input_files()` 直接注入文件到隐藏的 `<input type="file">`，让无头浏览器（无桌面 Linux 环境）也能完成原本需要 GUI 交互的文件上传
3. **端到端自动化** — 从本地文件生成到企微文档发布全链路自动完成，返回可直接访问的文档 URL

### 典型应用场景

让 AI 助手自动生成需求单、数据分析报告、项目周报等格式化文档，并一键发布到企微文档，团队成员通过链接直接查看和协作。适用于任何需要将结构化内容（含标题/表格/颜色标注）发布到企微文档的自动化工作流。

### 快速开始

```bash
# 安装依赖
pip install playwright && playwright install chromium

# 导入文件到企微文档
xvfb-run -a python3 scripts/import_to_wecom.py --file 周报.docx
```

详细说明请参考上方英文文档。
