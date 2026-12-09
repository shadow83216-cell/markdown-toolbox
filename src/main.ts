import './style.css';
import { marked } from 'marked';
import hljs from 'highlight.js/lib/common';
import katex from 'katex';
import 'katex/dist/katex.min.css';
import { invoke } from '@tauri-apps/api/core';
import { listen } from '@tauri-apps/api/event';
import { getCurrentWindow } from '@tauri-apps/api/window';
import { open, save as saveDialog } from '@tauri-apps/plugin-dialog';
import { writeFile } from '@tauri-apps/plugin-fs';
import { AlignmentType, Document, HeadingLevel, Packer, Paragraph, TextRun } from 'docx';

type ViewMode = 'split' | 'editor' | 'preview';
type Theme = 'dark' | 'light';
type RecentDocument = { path: string; name: string; openedAt: number };

const VERSION = 'v261206A';
const AUTOSAVE_KEY = 'markdown-toolbox.autosave';
const RECENT_KEY = 'markdown-toolbox.recent';
const LAST_PATH_KEY = 'markdown-toolbox.last-path';
const THEME_KEY = 'markdown-toolbox.theme';
const IS_MAC = /Macintosh|MacIntel|MacPPC|Mac68K/i.test(`${navigator.userAgent} ${navigator.platform}`);
const PLATFORM_LABEL = IS_MAC ? 'macOS 桌面版' : 'Windows 桌面版';
const initialMarkdown = `# 欢迎使用 Markdown工具箱

这是正式开发中的桌面版工作区。左侧编辑，右侧实时预览。

## 支持的 Markdown

你可以使用 **粗体**、*斜体*、[链接](https://github.com)、行内代码 \`const app = 'Lyra'\`，也可以写任务清单：

- [x] 原生文件打开与保存
- [x] 实时 Markdown 渲染
- [x] 代码高亮与数学公式
- [ ] Mermaid 图形渲染
- [ ] 原生 DOCX 导出

### 代码高亮

\`\`\`rust
fn main() {
    println!("Hello, Lyra studio!");
}
\`\`\`

### 数学公式

$$ E = mc^2 $$

> 好的工具应该让内容更快抵达纸面，而不是让人迷失在设置里。
`;

let markdown = '';
let filename = '未命名文档.md';
let currentPath: string | undefined;
let viewMode: ViewMode = 'split';
let theme: Theme = (localStorage.getItem(THEME_KEY) as Theme) || 'dark';
let saved = true;
let autosaveTimer: number | undefined;
let dragDepth = 0;
let splitRatio = 0.5;
const app = document.querySelector<HTMLDivElement>('#app')!;

marked.setOptions({ gfm: true, breaks: true });

function escapeHtml(value: string) {
  return value.replace(/[&<>"']/g, (char) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#039;' }[char]!));
}

function basename(path: string) {
  return path.split(/[\\/]/).pop() || path;
}

function withMarkdownExtension(path: string) {
  return basename(path).includes('.') ? path : `${path}.md`;
}

function isMarkdownPath(path: string) {
  return /\.(md|markdown)$/i.test(path);
}

function isSupportedTextPath(path: string) {
  return /\.(md|markdown|txt)$/i.test(path);
}

async function openPath(path: string, showToast = true) {
  if (!isSupportedTextPath(path)) {
    if (showToast) toast('仅支持打开 .md、.markdown 或 .txt 文件');
    return false;
  }
  try {
    markdown = await invoke<string>('read_document_text', { path });
    currentPath = path;
    filename = basename(path);
    saved = true;
    rememberRecent(path, filename);
    render();
    if (showToast) toast(`已打开 ${filename}`);
    return true;
  } catch (error) {
    console.error(error);
    if (showToast) toast(`无法打开 ${basename(path)}`);
    return false;
  }
}

function siblingPath(path: string | undefined, name: string) {
  if (!path) return name;
  const match = path.match(/^(.*)[\\/][^\\/]+$/);
  if (!match) return name;
  return `${match[1]}${path.includes('\\') ? '\\' : '/'}${name}`;
}

async function waitForPrintLayout() {
  await Promise.race([
    document.fonts.ready,
    new Promise<void>((resolve) => window.setTimeout(resolve, 800))
  ]);
  await Promise.race([
    Promise.all(Array.from(document.images).map((image) => image.complete
      ? Promise.resolve()
      : new Promise<void>((resolve) => {
        image.addEventListener('load', () => resolve(), { once: true });
        image.addEventListener('error', () => resolve(), { once: true });
      }))),
    new Promise<void>((resolve) => window.setTimeout(resolve, 1500))
  ]);
  await new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve())));
  await new Promise<void>((resolve) => window.setTimeout(resolve, 80));
}

function getRecent(): RecentDocument[] {
  try { return JSON.parse(localStorage.getItem(RECENT_KEY) || '[]') as RecentDocument[]; } catch { return []; }
}

function rememberRecent(path: string, name: string) {
  const next = [{ path, name, openedAt: Date.now() }, ...getRecent().filter((item) => item.path !== path)].slice(0, 8);
  localStorage.setItem(RECENT_KEY, JSON.stringify(next));
  localStorage.setItem(LAST_PATH_KEY, path);
}

function lastPath() {
  return localStorage.getItem(LAST_PATH_KEY) || undefined;
}

function renderMath(source: string) {
  const mathBlocks: string[] = [];
  const replaced = source.replace(/\$\$([\s\S]+?)\$\$/g, (_, expression: string) => {
    const index = mathBlocks.push(expression.trim()) - 1;
    return `\n<div class="math-placeholder" data-math="${index}"></div>\n`;
  });
  const parsed = marked.parse(replaced) as string;
  return parsed.replace(/<div class="math-placeholder" data-math="(\d+)"><\/div>/g, (_, index: string) => {
    try { return `<div class="math-block">${katex.renderToString(mathBlocks[Number(index)], { displayMode: true, throwOnError: false })}</div>`; }
    catch { return `<pre class="math-error">${escapeHtml(mathBlocks[Number(index)])}</pre>`; }
  });
}

marked.use({
  renderer: {
    code({ text, lang }) {
      const language = lang && hljs.getLanguage(lang) ? lang : '';
      const highlighted = language ? hljs.highlight(text, { language }).value : hljs.highlightAuto(text).value;
      const label = escapeHtml(lang || 'text');
      if (lang?.toLowerCase() === 'mermaid') return `<div class="mermaid-placeholder"><div class="mermaid-label">MERMAID</div><pre>${escapeHtml(text)}</pre><div class="mermaid-note">图形渲染模块接入中</div></div>`;
      return `<pre class="code-block"><div class="code-label">${label}</div><code class="hljs language-${escapeHtml(lang || 'text')}">${highlighted}</code></pre>`;
    },
    link({ href, title, tokens }) {
      const safeHref = escapeHtml(href || '#');
      const titleAttr = title ? ` title="${escapeHtml(title)}"` : '';
      return `<a href="${safeHref}"${titleAttr} target="_blank" rel="noreferrer">${this.parser.parseInline(tokens)}</a>`;
    }
  }
});

function renderMarkdown(source: string) {
  return renderMath(source);
}

function documentStats() {
  const words = markdown.trim() ? markdown.trim().split(/\s+/).length : 0;
  return `${markdown.length} 字符 · ${words} 词`;
}

function toast(message: string) {
  const node = document.querySelector<HTMLDivElement>('#toast');
  if (!node) return;
  node.textContent = message;
  node.classList.add('show');
  window.setTimeout(() => node.classList.remove('show'), 2400);
}

function updateAutosave() {
  window.clearTimeout(autosaveTimer);
  autosaveTimer = window.setTimeout(() => {
    if (!saved) localStorage.setItem(AUTOSAVE_KEY, JSON.stringify({ markdown, filename, currentPath, savedAt: Date.now() }));
  }, 900);
}

function downloadFile(content: string | Blob, name: string, type?: string) {
  const blob = content instanceof Blob ? content : new Blob([content], { type });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a'); link.href = url; link.download = name; link.click();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}

async function openDocument() {
  try {
    const selected = await open({ defaultPath: lastPath(), multiple: false, directory: false, filters: [{ name: 'Markdown', extensions: ['md', 'markdown', 'txt'] }] });
    if (typeof selected === 'string') {
      await openPath(selected);
      return;
    }
  } catch { /* Browser preview fallback below. */ }
  const input = document.createElement('input'); input.type = 'file'; input.accept = '.md,.markdown,.txt';
  input.onchange = () => { const file = input.files?.[0]; if (!file) return; const reader = new FileReader(); reader.onload = () => { markdown = String(reader.result); filename = file.name; currentPath = undefined; saved = true; render(); toast(`已打开 ${file.name}`); }; reader.readAsText(file); };
  input.click();
}

function setDropHighlight(active: boolean) {
  document.body.classList.toggle('dragging-file', active);
}

async function handleDroppedPaths(paths: string[]) {
  const path = paths.find(isMarkdownPath);
  if (!path) {
    toast('请拖入 .md 或 .markdown 文件');
    return;
  }
  await openPath(path);
}

async function initializeFileIngress() {
  try {
    const startupPaths = await invoke<string[]>('startup_files');
    const path = startupPaths.find(isMarkdownPath);
    if (path) await openPath(path);
  } catch { /* Browser preview or older build. */ }

  try {
    await getCurrentWindow().onDragDropEvent(async (event) => {
      if (event.payload.type === 'enter') {
        dragDepth += 1;
        setDropHighlight(true);
      } else if (event.payload.type === 'leave') {
        dragDepth = 0;
        setDropHighlight(false);
      } else if (event.payload.type === 'drop') {
        dragDepth = 0;
        setDropHighlight(false);
        await handleDroppedPaths(event.payload.paths);
      }
    });
    await listen<string[]>('markdown-toolbox://open-files', async (event) => {
      const path = event.payload.find(isMarkdownPath);
      if (path) await openPath(path);
    });
  } catch { /* Browser preview without Tauri events. */ }
}

function newDocument() {
  markdown = '';
  filename = '未命名文档.md';
  currentPath = undefined;
  saved = true;
  localStorage.removeItem(AUTOSAVE_KEY);
  render();
  toast('已新建空白文档');
}

async function saveDocument(saveAs = false) {
  let target = currentPath;
  if (!target || saveAs) {
    let selected: string | null = null;
    let dialogFailed = false;
    try {
      selected = await saveDialog({ defaultPath: lastPath() || filename, filters: [{ name: 'Markdown', extensions: ['md'] }] });
    } catch { dialogFailed = true; }
    if (!dialogFailed) {
      if (typeof selected !== 'string') return;
      target = withMarkdownExtension(selected);
    }
  }
  if (target) {
    try {
      await invoke('write_document_text', { path: target, contents: markdown });
      currentPath = target;
      filename = basename(target);
      saved = true;
      rememberRecent(target, filename);
      localStorage.removeItem(AUTOSAVE_KEY);
      render();
      toast(`已保存 ${filename}`);
      return;
    } catch (error) {
      toast(`保存失败：${String(error)}`);
      return;
    }
  }
  downloadFile(markdown, filename.endsWith('.md') ? filename : `${filename}.md`, 'text/markdown;charset=utf-8'); saved = true; render(); toast('已下载 Markdown 文件');
}

function docxParagraphs() {
  return markdown.split(/\r?\n/).map((line) => {
    const heading = line.match(/^(#{1,6})\s+(.+)$/);
    if (heading) {
      const levels = [HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3, HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6];
      return new Paragraph({ heading: levels[heading[1].length - 1], children: [new TextRun(heading[2])] });
    }
    const bullet = line.match(/^\s*[-*+]\s+(?:\[[ xX]\]\s+)?(.+)$/);
    if (bullet) return new Paragraph({ bullet: { level: 0 }, children: [new TextRun(bullet[1])] });
    const ordered = line.match(/^\s*\d+[.)]\s+(.+)$/);
    if (ordered) return new Paragraph({ numbering: { reference: 'markdown-numbering', level: 0 }, children: [new TextRun(ordered[1])] });
    if (line.startsWith('> ')) return new Paragraph({ indent: { left: 720 }, children: [new TextRun({ text: line.slice(2), italics: true, color: '52716D' })] });
    if (line.startsWith('```')) return new Paragraph({ children: [new TextRun({ text: line.slice(3) || 'code', bold: true, color: '327C72' })] });
    return new Paragraph({ children: [new TextRun(line)] });
  });
}

async function exportDocx(base: string) {
  const document = new Document({ sections: [{ properties: {}, children: docxParagraphs() }] });
  const blob = await Packer.toBlob(document);
  const bytes = new Uint8Array(await blob.arrayBuffer());
  try {
    const selected = await saveDialog({ defaultPath: siblingPath(lastPath(), `${base}.docx`), filters: [{ name: 'Word 文档', extensions: ['docx'] }] });
    if (typeof selected === 'string') { await writeFile(selected, bytes); toast(`已导出 ${basename(selected)}`); return; }
  } catch { /* Browser preview fallback below. */ }
  downloadFile(blob, `${base}.docx`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
  toast('已下载 DOCX 文档');
}

async function exportPdf(base: string) {
  if (IS_MAC) {
    toast('请在系统打印窗口左下角选择“PDF”→“存储为 PDF”');
    await printDocument();
    return;
  }

  let selected: string | null;
  try {
    selected = await saveDialog({ defaultPath: siblingPath(lastPath(), `${base}.pdf`), filters: [{ name: 'PDF 文档', extensions: ['pdf'] }] });
  } catch (error) {
    toast(`无法打开保存对话框：${String(error)}`);
    return;
  }
  if (typeof selected !== 'string') return;
  const outputPath = selected.toLowerCase().endsWith('.pdf') ? selected : `${selected}.pdf`;

  const previousMode = viewMode;
  viewMode = 'preview';
  document.body.classList.add('exporting-pdf');
  render();
  await waitForPrintLayout();
  toast('正在生成 PDF…');
  let message: string;
  try {
    await invoke('export_pdf', { path: outputPath });
    message = `已导出 ${basename(outputPath)}`;
  } catch (error) {
    message = `PDF 导出失败：${String(error)}`;
  } finally {
    document.body.classList.remove('exporting-pdf');
    viewMode = previousMode;
    render();
    toast(message!);
  }
}

async function printDocument() {
  const previousMode = viewMode;
  viewMode = 'preview';
  document.body.classList.add('exporting-pdf');
  render();
  await waitForPrintLayout();
  let restored = false;
  const restore = () => {
    if (restored) return;
    restored = true;
    document.body.classList.remove('exporting-pdf');
    viewMode = previousMode;
    render();
  };
  window.onafterprint = restore;
  window.print();
  window.setTimeout(restore, 1000);
}

function exportDocument(kind: string) {
  document.querySelector('#export-menu')?.classList.remove('open');
  const base = filename.replace(/\.md$/i, '') || '未命名文档';
  const body = renderMarkdown(markdown);
  const style = `body{font-family:Microsoft YaHei,SimSun,Arial;max-width:820px;margin:48px auto;line-height:1.8;color:#243033;background:#fff}h1,h2,h3{color:#154d4d}pre{background:#eef3f2;padding:16px;overflow:auto}table{border-collapse:collapse;width:100%}td,th{border:1px solid #ccd8d5;padding:8px 12px}.math-block{text-align:center;margin:20px 0}`;
  if (kind === 'html') downloadFile(`<!doctype html><html lang="zh-CN"><meta charset="utf-8"><title>${escapeHtml(base)}</title><style>${style}</style><article>${body}</article></html>`, `${base}.html`, 'text/html;charset=utf-8');
  if (kind === 'word') { void exportDocx(base); return; }
  if (kind === 'pdf') { void exportPdf(base); return; }
  if (kind === 'print') void printDocument();
}

function toggleTheme() {
  theme = theme === 'dark' ? 'light' : 'dark';
  localStorage.setItem(THEME_KEY, theme);
  render();
  toast(theme === 'dark' ? '已切换到深色主题' : '已切换到浅色主题');
}

function applySplitRatio() {
  const panels = document.querySelector<HTMLElement>('.panels');
  if (!panels) return;
  panels.style.gridTemplateColumns = viewMode === 'split' ? `${splitRatio}fr 7px ${1 - splitRatio}fr` : '';
}

function bindSplitDivider() {
  const divider = document.querySelector<HTMLDivElement>('#split-divider');
  if (!divider) return;
  divider.addEventListener('pointerdown', (event) => {
    if (viewMode !== 'split' || event.button !== 0) return;
    const panels = document.querySelector<HTMLElement>('.panels');
    if (!panels) return;
    event.preventDefault();
    const rect = panels.getBoundingClientRect();
    document.body.classList.add('resizing-split');
    divider.classList.add('active');
    const move = (moveEvent: PointerEvent) => {
      const ratio = (moveEvent.clientX - rect.left) / rect.width;
      splitRatio = Math.min(0.8, Math.max(0.2, ratio));
      applySplitRatio();
    };
    const stop = () => {
      document.body.classList.remove('resizing-split');
      divider.classList.remove('active');
      window.removeEventListener('pointermove', move);
      window.removeEventListener('pointerup', stop);
      window.removeEventListener('pointercancel', stop);
    };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', stop);
    window.addEventListener('pointercancel', stop);
  });
  divider.addEventListener('dblclick', () => {
    splitRatio = 0.5;
    applySplitRatio();
    toast('分栏已恢复为平均宽度');
  });
}

function render() {
  document.documentElement.dataset.theme = theme;
  app.innerHTML = `<div class="shell"><aside class="rail"><div class="brand-mark"><span></span><span></span><span></span><i></i></div><div class="rail-separator"></div><button class="rail-button active" title="写作"><span class="rail-icon">✎</span><small>写作</small></button><button class="rail-button" id="recent-btn" title="最近文件"><span class="rail-icon">▱</span><small>最近</small></button><button class="rail-button" id="theme-btn" title="切换主题"><span class="rail-icon">${theme === 'dark' ? '☼' : '☾'}</span><small>${theme === 'dark' ? '浅色' : '深色'}</small></button><div class="rail-bottom"><span class="status-dot"></span><small>就绪</small></div></aside><main class="main"><header class="topbar"><div class="doc-meta"><div class="doc-icon">M</div><div><div class="doc-name">${escapeHtml(filename)}</div><div class="doc-state"><span class="live-dot ${saved ? '' : 'unsaved'}"></span>${saved ? '已保存' : '有未保存修改'}</div></div></div><div class="top-actions"><button class="ghost-button" id="new-btn">新建 <kbd>${IS_MAC ? "⌘" : "Ctrl"} N</kbd></button><button class="ghost-button" id="open-btn">打开文件 <kbd>${IS_MAC ? "⌘" : "Ctrl"} O</kbd></button><button class="ghost-button" id="save-btn">保存 <kbd>${IS_MAC ? "⌘" : "Ctrl"} S</kbd></button><button class="ghost-button" id="save-as-btn">另存为</button><button class="primary-button" id="export-btn">导出 <span>⌄</span></button></div></header><section class="workspace"><div class="workspace-head"><div class="breadcrumbs"><span>我的文档</span><b>/</b><strong>${escapeHtml(filename.replace(/\.md$/, ''))}</strong></div><div class="view-switcher"><button class="switch ${viewMode === 'editor' ? 'selected' : ''}" data-view="editor">编辑器</button><button class="switch ${viewMode === 'split' ? 'selected' : ''}" data-view="split">分栏</button><button class="switch ${viewMode === 'preview' ? 'selected' : ''}" data-view="preview">预览</button></div></div><div class="panels ${viewMode}"><section class="editor-panel"><div class="panel-label"><span>MARKDOWN</span><span class="panel-hint">正在编辑</span></div><textarea id="editor" spellcheck="false" aria-label="Markdown 编辑器">${escapeHtml(markdown)}</textarea><div class="editor-footer"><span>Markdown</span><span>UTF-8</span><span>换行：LF</span></div></section><div class="split-divider" id="split-divider" role="separator" aria-orientation="vertical" title="拖动调整左右宽度，双击恢复平均分栏"><span></span></div><section class="preview-panel"><div class="panel-label"><span>预览</span><span class="panel-hint">实时渲染</span></div><article class="paper">${renderMarkdown(markdown)}</article></section></div></section><footer class="statusbar"><div><span class="footer-brand">Markdown工具箱</span><span class="version">${VERSION}</span></div><div><span>${documentStats()}</span><span>${PLATFORM_LABEL}</span></div></footer></main></div><div class="recent-popover" id="recent-popover"><div class="menu-title">最近打开</div>${getRecent().length ? getRecent().map((item) => `<button class="recent-item" data-recent-path="${escapeHtml(item.path)}"><b>${escapeHtml(item.name)}</b><small>${escapeHtml(item.path)}</small></button>`).join('') : '<div class="empty-recent">还没有最近打开的文档</div>'}</div><div class="export-menu" id="export-menu"><div class="menu-title">导出当前文档</div><button data-export="pdf"><span class="menu-symbol pdf">P</span><span><b>${IS_MAC ? '保存为 PDF' : '导出 PDF 文件'}</b><small>${IS_MAC ? '在系统打印窗口选择“存储为 PDF”' : '直接保存，不经过打印机'}</small></span></button><button data-export="print"><span class="menu-symbol print">⌘</span><span><b>打印</b><small>打开系统打印对话框</small></span></button><button data-export="word"><span class="menu-symbol word">W</span><span><b>Word DOCX</b><small>生成真正的 .docx 文件</small></span></button><button data-export="html"><span class="menu-symbol html">H</span><span><b>HTML 网页</b><small>保留预览样式</small></span></button></div><div class="toast" id="toast"></div>`;
  bindEvents();
  applySplitRatio();
}

function bindEvents() {
  document.querySelectorAll<HTMLButtonElement>('[data-view]').forEach((button) => button.addEventListener('click', () => { viewMode = button.dataset.view as ViewMode; render(); }));
  const editor = document.querySelector<HTMLTextAreaElement>('#editor');
  editor?.addEventListener('input', () => { markdown = editor.value; saved = false; const paper = document.querySelector('.paper'); if (paper) paper.innerHTML = renderMarkdown(markdown); const status = document.querySelector('.statusbar'); if (status) status.querySelector('div:last-child')!.innerHTML = `<span>${documentStats()}</span><span>${PLATFORM_LABEL}</span>`; updateAutosave(); });
  document.querySelector('#new-btn')?.addEventListener('click', newDocument);
  document.querySelector('#open-btn')?.addEventListener('click', () => void openDocument());
  document.querySelector('#save-btn')?.addEventListener('click', () => void saveDocument());
  document.querySelector('#save-as-btn')?.addEventListener('click', () => void saveDocument(true));
  document.querySelector('#theme-btn')?.addEventListener('click', toggleTheme);
  bindSplitDivider();
  document.querySelector('#export-btn')?.addEventListener('click', () => document.querySelector('#export-menu')?.classList.toggle('open'));
  document.querySelector('#recent-btn')?.addEventListener('click', () => document.querySelector('#recent-popover')?.classList.toggle('open'));
  document.querySelectorAll<HTMLButtonElement>('[data-recent-path]').forEach((button) => button.addEventListener('click', async () => { await openPath(button.dataset.recentPath!); }));
  document.querySelectorAll<HTMLButtonElement>('[data-export]').forEach((button) => button.addEventListener('click', () => exportDocument(button.dataset.export!)));
  document.addEventListener('keydown', (event) => { if (!(event.ctrlKey || event.metaKey)) return; if (event.key.toLowerCase() === 's') { event.preventDefault(); void saveDocument(); } if (event.key.toLowerCase() === 'n') { event.preventDefault(); newDocument(); } if (event.key.toLowerCase() === 'o') { event.preventDefault(); void openDocument(); } });
}

render();
void initializeFileIngress();
