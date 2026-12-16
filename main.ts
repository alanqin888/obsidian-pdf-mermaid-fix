import { App, FileSystemAdapter, loadMermaid, MarkdownView, Notice, Plugin, PluginSettingTab, Setting, TFile } from 'obsidian';
import { execFile } from 'child_process';
import * as path from 'path';
import {
	buildPdfHtml,
	extractCoverAndBody,
	printHtmlToPdfWithElectron,
	renderMarkdownToHtml,
} from './pdf_exporter';

interface PluginSettings {
	pythonScriptPath: string;
}

const DEFAULT_SETTINGS: PluginSettings = {
	pythonScriptPath: ''
}

interface ObsidianApp extends App {
	commands: {
		executeCommandById(id: string): void;
	};
}

export default class PdfMermaidFixPlugin extends Plugin {
	settings: PluginSettings;

	async onload() {
		await this.loadSettings();

		this.addSettingTab(new MdExportSettingTab(this.app, this));

		this.addCommand({
			id: 'export-to-word',
			name: 'Export active file to Word',
			checkCallback: (checking: boolean) => {
				const markdownView = this.app.workspace.getActiveViewOfType(MarkdownView);
				if (markdownView && markdownView.file) {
					if (!checking) {
						void this.exportToWord(markdownView.file);
					}
					return true;
				}
				return false;
			}
		});

		this.addCommand({
			id: 'export-to-pdf',
			name: 'Export active file to PDF (Direct Engine)',
			checkCallback: (checking: boolean) => {
				const markdownView = this.app.workspace.getActiveViewOfType(MarkdownView);
				if (markdownView && markdownView.file) {
					if (!checking) {
						void this.exportToPdf(markdownView.file);
					}
					return true;
				}
				return false;
			}
		});

		// 注册文件浏览器右键菜单
		this.registerEvent(
			this.app.workspace.on('file-menu', (menu, file) => {
				if (file instanceof TFile && file.extension === 'md') {
					menu.addItem((item) => {
						item.setTitle('Export to Word')
							.setIcon('document')
							.onClick(() => {
								void this.exportToWord(file);
							});
					});
					menu.addItem((item) => {
						item.setTitle('Export to PDF (Direct Engine)')
							.setIcon('pdf-file')
							.onClick(() => {
								void this.exportToPdf(file);
							});
					});
				}
			})
		);

		// 注册编辑器标题栏更多菜单
		this.registerEvent(
			this.app.workspace.on('editor-menu', (menu) => {
				const activeView = this.app.workspace.getActiveViewOfType(MarkdownView);
				if (activeView && activeView.file) {
					menu.addItem((item) => {
						item.setTitle('Export to Word')
							.setIcon('document')
							.onClick(() => {
								if (activeView.file) {
									void this.exportToWord(activeView.file);
								}
							});
					});
					menu.addItem((item) => {
						item.setTitle('Export to PDF (Direct Engine)')
							.setIcon('pdf-file')
							.onClick(() => {
								if (activeView.file) {
									void this.exportToPdf(activeView.file);
								}
							});
					});
				}
			})
		);
	}

	onunload() {
		// Cleanup
	}

	async loadSettings() {
		this.settings = Object.assign({}, DEFAULT_SETTINGS, await this.loadData()) as PluginSettings;
	}

	async saveSettings() {
		await this.saveData(this.settings);
	}

	async exportToPdf(file: TFile) {
		new Notice('Starting High-Quality PDF export...');
		try {
			const adapter = this.app.vault.adapter;
			if (!(adapter instanceof FileSystemAdapter)) {
				new Notice('Error: Cannot determine vault absolute path.');
				return;
			}
			const basePath = adapter.getBasePath();
			const absoluteInputPath = path.join(basePath, file.path);
			const absoluteOutputPath = absoluteInputPath.replace(/\.md$/, '.pdf');

			const mdContent = await this.app.vault.read(file);
			const { title, tableHtml, bodyMd } = extractCoverAndBody(mdContent);

			let cachedMermaid: unknown = null;
			const renderMermaid = async (code: string, index: number): Promise<string | null> => {
				if (!cachedMermaid) {
					cachedMermaid = await loadMermaid();
				}
				const mermaid = cachedMermaid as {
					render?: (id: string, text: string, container?: HTMLElement) => Promise<{ svg: string } | string>;
				};
				if (!mermaid || typeof mermaid.render !== 'function') {
					return null;
				}

				const themedCode = /^\s*%%\{init:/i.test(code)
					? code
					: `%%{init: {'theme': 'neutral'}}%%\n${code}`;

				const tempEl = document.createElement('div');
				tempEl.style.position = 'fixed';
				tempEl.style.left = '-99999px';
				tempEl.style.top = '-99999px';
				tempEl.style.width = '1000px';
				tempEl.style.visibility = 'hidden';
				tempEl.style.pointerEvents = 'none';
				document.body.appendChild(tempEl);

				try {
					const renderId = `md-export-mermaid-${Date.now()}-${index}`;
					const res = await mermaid.render(renderId, themedCode, tempEl);
					if (typeof res === 'string') {
						return res;
					}
					if (res && typeof res === 'object' && typeof res.svg === 'string') {
						return res.svg;
					}
					return null;
				} catch (err) {
					console.warn(`Mermaid render failed at block ${index}:`, err);
					return null;
				} finally {
					tempEl.remove();
				}
			};

			const bodyHtml = await renderMarkdownToHtml(bodyMd, renderMermaid);
			const html = buildPdfHtml(title, tableHtml, bodyHtml);
			await printHtmlToPdfWithElectron(html, absoluteOutputPath);

			new Notice('PDF export complete! Saved as: ' + file.path.replace(/\.md$/, '.pdf'));
		} catch (error) {
			const err = error as Error;
			console.error('Failed to export PDF:', err);
			new Notice(`PDF export failed: ${err.message}`);
		}
	}

	async exportToWord(file: TFile) {
		new Notice('Starting Word export via Python script...');
		try {
			const adapter = this.app.vault.adapter;
			if (!(adapter instanceof FileSystemAdapter)) {
				new Notice('Error: Cannot determine vault absolute path.');
				return;
			}
			const basePath = adapter.getBasePath();
			const absoluteInputPath = path.join(basePath, file.path);
			const absoluteOutputPath = absoluteInputPath.replace(/\.md$/, '.docx');

			// 动态解析自带的脚本路径，如果设置项为空，则默认使用插件目录下的脚本
			const pluginDir = path.join(basePath, this.app.vault.configDir, 'plugins', this.manifest.id);
			const bundledScriptPath = path.join(pluginDir, 'md_to_docx.py');
			const scriptPath = this.settings.pythonScriptPath || bundledScriptPath;
			
			// 解决 macOS GUI 应用环境变量 PATH 缺失的问题，优先尝试 Homebrew 路径，最后尝试系统自带 python3
			const pythonPaths = ['/opt/homebrew/bin/python3', '/usr/local/bin/python3', 'python3'];
			
			const tryRun = (index: number) => {
				if (index >= pythonPaths.length) {
					new Notice('Word export failed. Python3 not found in standard paths.');
					return;
				}
				const py = pythonPaths[index];

				execFile(py, [scriptPath, absoluteInputPath, '-o', absoluteOutputPath], (error, stdout, stderr) => {
					if (error) {
						console.error(`exec error with ${py}: ${error.message}`);
						
						if ((error as NodeJS.ErrnoException).code === 'ENOENT') {
							tryRun(index + 1);
							return;
						}

						// 检查是否缺少必要的 Python 库
						const fullErr = error.message + '\n' + (stderr || '');
						if (fullErr.includes("No module named 'docx'")) {
							new Notice('Word export failed: Missing Python package "python-docx". Please run "pip install python-docx Pillow" in terminal.', 10000);
						} else if (fullErr.includes("No module named 'PIL'") || fullErr.includes("No module named 'Pillow'")) {
							new Notice('Word export failed: Missing Python package "Pillow". Please run "pip install python-docx Pillow" in terminal.', 10000);
						} else {
							new Notice(`Word export failed: ${error.message}`);
						}
						return;
					}
					if (stderr) {
						console.warn(`stderr: ${stderr}`);
					}
					new Notice('Word export complete! Saved as: ' + file.path.replace(/\.md$/, '.docx'));
				});
			};

			tryRun(0);
		} catch (error) {
			const err = error as Error;
			console.error(err);
			new Notice(`An error occurred while preparing Word export: ${err.message}`);
		}
	}
}

class MdExportSettingTab extends PluginSettingTab {
	plugin: PdfMermaidFixPlugin;

	constructor(app: App, plugin: PdfMermaidFixPlugin) {
		super(app, plugin);
		this.plugin = plugin;
	}

	display(): void {
		const {containerEl} = this;
		containerEl.empty();

		new Setting(containerEl)
			.setName('Python script path')
			.setDesc('Absolute path to your md_to_docx.py script (Leave empty to use the built-in bundled script).')
			.addText(text => text
				.setPlaceholder('Leave empty to use default bundled script')
				.setValue(this.plugin.settings.pythonScriptPath)
				.onChange(async (value) => {
					this.plugin.settings.pythonScriptPath = value;
					await this.plugin.saveSettings();
				}));
	}
}
