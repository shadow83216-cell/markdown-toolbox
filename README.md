# Markdown工具箱

一个面向 Windows 与 macOS 的轻量 Markdown 编辑、实时预览与导出工具。

> 天琴工作室（Lyra studio）出品 - 海舟（Lyrazhou）制作

当前版本：`v261206A`

## 当前开发状态

项目使用 Tauri 2 构建桌面应用。现有功能包括原生文件打开、保存、另存为、最近文件记录、自动保存、Markdown 实时渲染、代码高亮、KaTeX 数学公式、深色/浅色主题、DOCX 导出和 HTML 导出。Windows 版可直接导出 PDF；macOS 版通过系统打印窗口的“存储为 PDF”保存。`.md` 和 `.markdown` 文件可拖入窗口打开，分栏模式可拖动调整宽度。Mermaid 图形渲染仍在后续开发中。

## 技术方案

桌面端采用 Rust + Tauri 2，前端使用 TypeScript/CSS、Marked、Highlight.js 和 KaTeX。Windows 使用系统 WebView2；macOS 使用系统 WKWebView。文件读取与保存由 Rust 原生命令完成。Windows 安装版注册 `.md` 和 `.markdown` 文件关联；macOS 构建使用应用包内配置的文件类型关联。

## Windows 文件关联

安装版会注册 `.md` 和 `.markdown` 文件类型。安装完成后，双击 Markdown 文件即可用《Markdown工具箱》打开；也可以右键文件，选择“打开方式 → 选择其他应用 → Markdown工具箱”，并勾选“始终使用此应用”。如果系统仍保留旧的默认程序，重新执行一次上述“打开方式”选择即可刷新 Windows 的用户选择。

## 开发

```bash
pnpm install
pnpm dev
```

生产构建：

```bash
pnpm build
```

运行桌面开发版或构建当前操作系统的默认安装包：

```bash
pnpm tauri dev
pnpm tauri build
```

## macOS 构建与使用

在 Mac 上安装 Xcode Command Line Tools、Rust、Node.js 22 和 pnpm 后，运行：

```bash
pnpm install --frozen-lockfile
pnpm tauri dev
```

构建 DMG 安装包：

```bash
pnpm tauri build --bundles dmg
```

DMG 位于 `src-tauri/target/release/bundle/dmg/`。GitHub Actions 会在向 `main` 推送或手动运行 macOS build 工作流时生成 universal DMG，同时支持 Apple Silicon 和 Intel。该构建未签名与公证，首次打开时请在 Finder 中按住 Control 点按应用并选择“打开”。

macOS 版的 PDF 导出会打开系统打印窗口。选择左下角“PDF”菜单中的“存储为 PDF”即可保存。

## Windows 发布

Windows 发布建议同时产出 NSIS 安装包和绿色版目录。Windows 安装包应在 Windows runner 或 Windows 本机执行 `pnpm tauri build`。

## 版本号

版本号遵循 `vYYMMDD字母`，例如 `v261201A`。每天从 A 开始，同一天的构建可递增为 B、C、D。
