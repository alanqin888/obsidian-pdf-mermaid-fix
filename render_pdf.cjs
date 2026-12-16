const fs = require('fs');
const os = require('os');
const path = require('path');

function loadPlaywright() {
  const candidates = [
    process.env.PLAYWRIGHT_PATH || '',
    'playwright',
    'playwright-core',
    '/opt/homebrew/lib/node_modules/playwright',
    '/opt/homebrew/lib/node_modules/playwright-core',
    '/opt/homebrew/lib/node_modules/@playwright/cli/node_modules/playwright',
    '/opt/homebrew/lib/node_modules/@playwright/cli/node_modules/playwright-core',
    path.join(os.homedir(), '.hermes/node/lib/node_modules/@playwright/cli/node_modules/playwright'),
    path.join(os.homedir(), '.hermes/node/lib/node_modules/playwright'),
    path.join(os.homedir(), '.npm-global/lib/node_modules/playwright'),
    '/usr/local/lib/node_modules/playwright',
    '/usr/local/lib/node_modules/playwright-core',
    '/usr/local/lib/node_modules/@playwright/cli/node_modules/playwright'
  ].filter(Boolean);

  for (const candidate of candidates) {
    try {
      return require(candidate);
    } catch (err) {
      if (err && err.code === 'MODULE_NOT_FOUND') {
        continue;
      }
      throw err;
    }
  }

  throw new Error(
    'Cannot find module "playwright" or "playwright-core". Please install playwright globally or set PLAYWRIGHT_PATH.'
  );
}

const { chromium } = loadPlaywright();

async function convertMdToPdf(mdPath, outputPath) {
  const mdContent = fs.readFileSync(mdPath, 'utf8');
  
  // 提取大标题
  const titleMatch = mdContent.match(/^#\s+(.+)$/m);
  const title = titleMatch ? titleMatch[1] : '产品规划';
  
  // 提取引用/顶层元数据块 (支持带 > 和不带 > 的 key-value)
  const lines = mdContent.split('\n');
  const kvPairs = [];
  const metaLinesToRemove = [];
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

  // 渲染 2 列元数据表格 HTML (同 Word 版)
  let tableHtml = '';
  if (kvPairs.length > 0) {
    tableHtml = '<table class="cover-table">';
    for (const [k, v] of kvPairs) {
      const formattedV = v.replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>');
      tableHtml += `<tr><td class="cover-key">${k}</td><td class="cover-val">${formattedV}</td></tr>`;
    }
    tableHtml += '</table>';
  }

  // 提取正文并去除头部 H1 与封面元数据行
  let bodyMd = mdContent.replace(/^#\s+.+$/m, '');
  for (const row of metaLinesToRemove) {
    bodyMd = bodyMd.replace(row, '');
  }
  bodyMd = bodyMd.replace(/^\s*-{3,}\s*$/m, '');

  const html = `<!DOCTYPE html>
  <html>
  <head>
    <meta charset="utf-8">
    <script src="https://cdn.jsdelivr.net/npm/mermaid@10/dist/mermaid.min.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/marked/marked.min.js"></script>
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
      /* 行内代码标签 (Inline Code Badge - 完美契合 Obsidian 暖橙红高亮与浅金底纹) */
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
      
      /* 代码块 (Code Block) */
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
    <div class="content-body" id="content"></div>

    <script>
      const rawMd = ${JSON.stringify(bodyMd).replace(/<\/script>/gi, '<\\/script>')};
      document.getElementById('content').innerHTML = marked.parse(rawMd);
      
      // 渲染 Mermaid 代码块
      const mermaidNodes = [];
      document.querySelectorAll('pre code.language-mermaid').forEach((el) => {
        const pre = el.parentElement;
        const div = document.createElement('div');
        div.className = 'mermaid';
        div.textContent = el.textContent;
        pre.parentNode.replaceChild(div, pre);
        mermaidNodes.push(div);
      });
      
      mermaid.initialize({ startOnLoad: false, theme: 'neutral' });
      if (mermaidNodes.length > 0 && typeof mermaid.run === 'function') {
        mermaid.run({ nodes: mermaidNodes }).catch(console.error);
      }
    </script>
  </body>
  </html>`;

  const candidateChromePaths = [
    '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
    '/Applications/Google Chrome Canary.app/Contents/MacOS/Google Chrome Canary',
    '/Applications/Chromium.app/Contents/MacOS/Chromium',
    '/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge',
    '/usr/bin/google-chrome',
    '/usr/bin/google-chrome-stable',
    '/usr/bin/chromium-browser',
    '/usr/bin/chromium',
    'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
    'C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe',
    process.env.CHROME_PATH || ''
  ].filter(Boolean);

  const executablePath = candidateChromePaths.find(p => fs.existsSync(p));
  const launchOptions = { headless: true };
  if (executablePath) {
    launchOptions.executablePath = executablePath;
  }

  const browser = await chromium.launch(launchOptions);
  const page = await browser.newPage();
  await page.setContent(html, { waitUntil: 'networkidle' });
  // 等待 Mermaid 渲染完成
  await page.waitForSelector('.mermaid svg', { timeout: 5000 }).catch(() => {});
  await page.waitForTimeout(1000);
  
  await page.pdf({
    path: outputPath,
    format: 'A4',
    margin: { top: '0', bottom: '0', left: '0', right: '0' },
    printBackground: true
  });
  
  await browser.close();
  console.log('Successfully generated PDF:', outputPath);
}

const args = process.argv.slice(2);
if (args.length < 2) {
  console.error('Usage: node render_pdf.js <input.md> <output.pdf>');
  process.exit(1);
}

const inputMd = args[0];
const outputPdf = args[1];

convertMdToPdf(inputMd, outputPdf).catch(err => {
  console.error(err);
  process.exit(1);
});
