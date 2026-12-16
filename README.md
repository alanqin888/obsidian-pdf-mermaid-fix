# MD Export Pro (`obsidian-pdf-mermaid-fix`)

Zero-dependency offline A4 PDF export and polished Word (`.docx`) export plugin for Obsidian.

> **中文简介**：专为 Obsidian 打造的离线高精度导出插件。PDF 导出基于 Obsidian 内置 Electron `printToPDF`、本地打包的 `marked` 与官方 `loadMermaid()` 引擎，**无需安装 Node.js、Playwright、Chrome 或连接外网 CDN**，开箱即用；自动生成独立封面页与元数据表格，支持 A4 分页、Mermaid 流程图自适应缩放与暖橙金行内代码样式，并附带基于 Python 脚本的 Word（`.docx`）导出能力。

## Features

- **Zero-Dependency Offline PDF Export**: Uses Obsidian's built-in Electron `BrowserWindow.webContents.printToPDF()`, bundled `marked`, and Obsidian's native `loadMermaid()` API. No external Node.js, Playwright, Chrome, or internet CDN required.
- **Executive Cover Page & Metadata Table**: Automatically extracts the first H1 heading and top-level key-value metadata (with or without `>` blockquote prefix) into a dedicated A4 cover page.
- **Responsive Mermaid Rendering & Scaling**: Pre-renders Mermaid diagrams to inline SVG with `neutral` print theme and automatic page-break/width protection (`max-width: 100%`, `max-height: 18cm`), falling back gracefully to code blocks on syntax errors.
- **Clean Typography**: Styled A4 layout with dark-navy table headers, zebra striping, Obsidian-inspired warm amber inline code badges, and clean code blocks.
- **Word (`.docx`) Export**: Exports matching executive cover pages, tables, strikethroughs, and formatting via `md_to_docx.py` *(requires Python 3 with `python-docx` and `Pillow`)*.

## How to Use

1. Open any Markdown note in Obsidian.
2. Trigger export via any of the following entry points:
   - **Command Palette**: `Export active file to PDF (Direct Engine)` or `Export active file to Word`
   - **File Explorer Context Menu**: Right-click a `.md` file → `Export to PDF (Direct Engine)` / `Export to Word`
   - **Editor Menu**: Right-click inside the editor → `Export to PDF (Direct Engine)` / `Export to Word`
3. The generated `.pdf` or `.docx` file is saved in the same folder as your Markdown note.

## Manual Installation

1. Create a folder named `pdf-mermaid-fix` inside your vault's `.obsidian/plugins/` directory.
2. Copy `main.js`, `manifest.json`, `styles.css`, and (if using Word export) `md_to_docx.py` into that folder.
3. Reload Obsidian and enable **MD Export Pro** under **Settings → Community Plugins**.

### Optional Setup for Word (`.docx`) Export

```sh
pip3 install python-docx Pillow
```

You can also customize the Python script path in **Settings → MD Export Pro → Python script path** (leave empty to use the bundled `md_to_docx.py`).

## Development & Build

```sh
npm install
npm run build
```

## License

[MIT](LICENSE)
