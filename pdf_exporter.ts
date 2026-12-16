import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { Marked } from 'marked';

export interface CoverExtractResult {
	title: string;
	tableHtml: string;
	bodyMd: string;
}

export type MermaidRenderer = (code: string, index: number) => Promise<string | null>;

function escapeHtml(text: string): string {
	return text
		.replace(/&/g, '&amp;')
		.replace(/</g, '&lt;')
		.replace(/>/g, '&gt;')
		.replace(/"/g, '&quot;')
		.replace(/'/g, '&#39;');
}

function formatCoverValue(val: string): string {
	const escaped = escapeHtml(val);
	return escaped.replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>');
}

/**
 * 提取首个 H1 标题、顶部元数据键值表格与正文 Markdown。
 */
export function extractCoverAndBody(mdContent: string): CoverExtractResult {
	const titleMatch = mdContent.match(/^#\s+(.+)$/m);
	const rawTitle = titleMatch ? titleMatch[1].trim() : '产品规划';
	const title = escapeHtml(rawTitle);

	const lines = mdContent.split('\n');
	const kvPairs: Array<[string, string]> = [];
	const metaLinesToRemove: string[] = [];
	let firstH1Idx = -1;
	let firstH2Idx = 999999;

	for (let i = 0; i < lines.length; i++) {
		const l = lines[i].trim();
		if (!l) continue;
		if (/^#\s+/.test(l) && firstH1Idx === -1) {
			firstH1Idx = i;
			continue;
		}
		if (/^##\s+/.test(l)) {
			firstH2Idx = i;
			break;
		}
		if (firstH1Idx !== -1 && i < firstH2Idx) {
			if (/^-{3,}$/.test(l)) {
				metaLinesToRemove.push(lines[i]);
				continue;
			}
			const cleanL = l.startsWith('>') ? l.replace(/^>\s*/, '') : l;
			const m = cleanL.match(/^\*{0,2}([\u4e00-\u9fa5a-zA-Z0-9_（）\s]{2,12})\*{0,2}[：:]\s*(.+)$/);
			if (m) {
				kvPairs.push([m[1].trim(), m[2].trim()]);
				metaLinesToRemove.push(lines[i]);
			} else {
				break;
			}
		}
	}

	let tableHtml = '';
	if (kvPairs.length > 0) {
		tableHtml = '<table class="cover-table">';
		for (const [k, v] of kvPairs) {
			tableHtml += `<tr><td class="cover-key">${escapeHtml(k)}</td><td class="cover-val">${formatCoverValue(v)}</td></tr>`;
		}
		tableHtml += '</table>';
	}

	let bodyMd = mdContent.replace(/^#\s+.+$/m, '');
	for (const row of metaLinesToRemove) {
		bodyMd = bodyMd.replace(row, '');
	}
	bodyMd = bodyMd.replace(/^\s*-{3,}\s*$/m, '');

	return { title, tableHtml, bodyMd };
}

/**
 * 将 Markdown 正文解析为 HTML，并将 mermaid 代码块通过回调预渲染为内联 SVG。
 */
export async function renderMarkdownToHtml(
	bodyMd: string,
	renderMermaid?: MermaidRenderer
): Promise<string> {
	const mermaidBlocks: string[] = [];
	const placeholderPrefix = '<!--MD_EXPORT_MERMAID_';
	const placeholderSuffix = '-->';

	const markedInstance = new Marked({
		gfm: true,
		breaks: false,
	});

	markedInstance.use({
		renderer: {
			code(tokenOrCode: unknown, infostring?: string): string | false {
				let codeText = '';
				let lang = '';
				if (typeof tokenOrCode === 'string') {
					codeText = tokenOrCode;
					lang = (infostring || '').trim().toLowerCase();
				} else if (tokenOrCode && typeof tokenOrCode === 'object') {
					const token = tokenOrCode as { text?: string; lang?: string };
					codeText = token.text ?? '';
					lang = (token.lang || '').trim().toLowerCase();
				}

				if (lang === 'mermaid') {
					const idx = mermaidBlocks.length;
					mermaidBlocks.push(codeText);
					return `${placeholderPrefix}${idx}${placeholderSuffix}\n`;
				}

				return false;
			},
		},
	});

	let bodyHtml = await markedInstance.parse(bodyMd);

	for (let i = 0; i < mermaidBlocks.length; i++) {
		const code = mermaidBlocks[i];
		const placeholder = `${placeholderPrefix}${i}${placeholderSuffix}`;
		let replacement = `<pre><code class="language-mermaid">${escapeHtml(code)}</code></pre>`;

		if (renderMermaid) {
			try {
				const svg = await renderMermaid(code, i);
				if (svg && svg.trim().length > 0) {
					replacement = `<div class="mermaid">${svg}</div>`;
				}
			} catch (err) {
				console.warn(`Mermaid render failed at block ${i}:`, err);
			}
		}

		bodyHtml = bodyHtml.replace(placeholder, replacement);
	}

	return bodyHtml;
}

/**
 * 构建纯静态离线 PDF HTML（无外网依赖、无脚本标签）。
 */
export function buildPdfHtml(title: string, tableHtml: string, bodyHtml: string): string {
	return `<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <style>
    @page {
      size: A4;
      margin: 20mm 20mm 20mm 20mm;
    }
    body {
      font-family: -apple-system, BlinkMacSystemFont, 'PingFang SC', 'Hiragino Sans GB', 'Microsoft YaHei', sans-serif;
      color: #1F2937;
      font-size: 10.5pt;
      line-height: 1.6;
      margin: 0;
      padding: 0;
      -webkit-print-color-adjust: exact;
      print-color-adjust: exact;
    }

    /* 独立封面页 */
    .cover-page {
      height: 250mm;
      display: flex;
      flex-direction: column;
      justify-content: flex-start;
      page-break-after: always;
      break-after: page;
      padding-top: 50px;
      box-sizing: border-box;
    }
    .cover-title {
      text-align: center;
      font-size: 24pt;
      font-weight: bold;
      color: #0C1A32;
      margin-bottom: 30px;
      line-height: 1.3;
    }
    .cover-table {
      width: 100%;
      border-collapse: collapse;
      border: 1px solid #CBD5E1;
      margin-top: auto;
      margin-bottom: 20px;
    }
    .cover-key {
      width: 25%;
      background-color: #F1F5F9;
      color: #0C1A32;
      font-weight: bold;
      text-align: center;
      vertical-align: middle;
      padding: 12px 14px;
      border: 1px solid #CBD5E1;
      font-size: 10pt;
    }
    .cover-val {
      width: 75%;
      background-color: #FFFFFF;
      color: #1F2937;
      padding: 12px 16px;
      border: 1px solid #CBD5E1;
      font-size: 10pt;
      line-height: 1.5;
    }

    /* 正文页排版 */
    .content-body {
      padding-top: 0;
    }
    h2 {
      color: #0C1A32;
      font-size: 15pt;
      font-weight: bold;
      margin-top: 24px;
      margin-bottom: 8px;
      page-break-after: avoid;
      break-after: avoid;
    }
    h3 {
      color: #1E293B;
      font-size: 12.5pt;
      font-weight: bold;
      margin-top: 18px;
      margin-bottom: 6px;
      page-break-after: avoid;
      break-after: avoid;
    }
    p {
      margin: 6px 0;
    }
    ul, ol {
      margin: 6px 0;
      padding-left: 24px;
    }
    li {
      margin: 4px 0;
    }
    table:not(.cover-table) {
      width: 100%;
      border-collapse: collapse;
      margin: 16px 0;
      page-break-inside: avoid;
      break-inside: avoid;
    }
    table:not(.cover-table) th, table:not(.cover-table) td {
      border: 1px solid #CBD5E1;
      padding: 8px 12px;
      font-size: 9.5pt;
    }
    table:not(.cover-table) th {
      background-color: #0C1A32;
      color: #FFFFFF;
      font-weight: bold;
      text-align: left;
    }
    table:not(.cover-table) tr:nth-child(even) td {
      background-color: #F8FAFC;
    }

    /* 行内代码标签 */
    code:not(pre code) {
      color: #D97706;
      background-color: #FFFBEB;
      border: 1px solid #FDE68A;
      padding: 2px 6px;
      border-radius: 4px;
      font-family: "SFMono-Regular", Consolas, "Liberation Mono", Menlo, Courier, monospace;
      font-size: 0.9em;
      font-weight: 600;
    }

    /* 代码块 */
    pre {
      background-color: #F8FAFC;
      border: 1px solid #E2E8F0;
      border-radius: 6px;
      padding: 12px 16px;
      margin: 12px 0;
      overflow-x: auto;
      page-break-inside: avoid;
      break-inside: avoid;
    }
    pre code {
      color: #334155;
      font-family: "SFMono-Regular", Consolas, "Liberation Mono", Menlo, Courier, monospace;
      font-size: 9.5pt;
      line-height: 1.5;
      background-color: transparent;
      padding: 0;
      border: none;
    }

    .mermaid {
      display: flex;
      justify-content: center;
      align-items: center;
      margin: 20px auto;
      page-break-inside: avoid;
      break-inside: avoid;
    }
    .mermaid svg {
      max-height: 18cm !important;
      max-width: 100% !important;
    }
  </style>
</head>
<body>
  <div class="cover-page">
    <div class="cover-title">${title}</div>
    ${tableHtml}
  </div>
  <div class="content-body" id="content">${bodyHtml}</div>
</body>
</html>`;
}

/**
 * 使用 Obsidian 内置 Electron BrowserWindow.webContents.printToPDF 导出 PDF。
 */
export async function printHtmlToPdfWithElectron(html: string, outputPath: string): Promise<void> {
	// eslint-disable-next-line @typescript-eslint/no-var-requires
	const electron = require('electron');
	// eslint-disable-next-line @typescript-eslint/no-var-requires
	const remote = electron?.remote || require('@electron/remote');
	const BrowserWindow = remote?.BrowserWindow;
	if (!BrowserWindow) {
		throw new Error('Electron BrowserWindow is unavailable in this Obsidian environment.');
	}

	const tempHtmlPath = path.join(
		os.tmpdir(),
		`md-export-pro-${Date.now()}-${Math.random().toString(36).slice(2)}.html`
	);
	await fs.promises.writeFile(tempHtmlPath, html, 'utf8');

	const win = new BrowserWindow({
		show: false,
		width: 794,
		height: 1123,
		webPreferences: {
			nodeIntegration: false,
			contextIsolation: true,
		},
	});

	try {
		await win.loadFile(tempHtmlPath);
		await win.webContents
			.executeJavaScript('document.fonts ? document.fonts.ready.then(() => true) : true')
			.catch(() => {});

		const pdfBuffer = await win.webContents.printToPDF({
			pageSize: 'A4',
			printBackground: true,
			preferCSSPageSize: true,
			margins: { top: 0, bottom: 0, left: 0, right: 0 },
		});

		await fs.promises.writeFile(outputPath, Buffer.from(pdfBuffer));
	} finally {
		if (!win.isDestroyed()) {
			win.destroy();
		}
		await fs.promises.unlink(tempHtmlPath).catch(() => {});
	}
}
