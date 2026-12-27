<p align="center">
  <img src="assets/logo.svg" width="84" height="84" alt="CitePane logo" />
</p>

<h1 align="center">CitePane</h1>

<p align="center">
  <strong>AI 侧边栏学术精读与精准引用工作台（MCP App / SEP-1865）</strong><br/>
  在 AI 侧边栏直接精读 PDF 论文、Markdown 笔记、Word 稿件（原生数学公式）、Excel 表格与 PPT —— 划词一键将带页码和章节出处的引用胶囊挂入提问框。
</p>

<p align="center">
  <a href="https://glama.ai/mcp/servers/YsherLab/citepane"><img src="https://glama.ai/mcp/servers/YsherLab/citepane/badges/score.svg" alt="CitePane MCP server on Glama" /></a>
</p>

<p align="center">
  <a href="README.md">English</a> ·
  <a href="#核心能力">核心能力</a> ·
  <a href="#一键安装">一键安装</a> ·
  <a href="#citepane-pro-学术进阶版">CitePane Pro</a> ·
  <a href="#跨宿主兼容性">跨宿主兼容</a>
</p>

---

<p align="center">
  <img src="assets/hero-banner.jpg" width="100%" alt="CitePane — AI 侧边栏学术精读与精准引用工作台" />
</p>

## 为什么做 CitePane？

平时用 AI 读英文顶会论文或改写 Word 稿件/基金本子时，经常要来回切屏、复制一堆带断行乱码的 PDF 文字，问完之后连出处在第几页、哪一节都对不上。

**CitePane** 把一个 100% 本地离线、零外网依赖的学术文档工作台直接装进你的 AI 侧边栏：

- **本地离线渲染，隐私安全**：所有文件解析与渲染（`pdfjs-dist` 内置主线程 Worker、`marked`、`docx-preview` + OMML 数学公式、`xlsx` 原版样式、`pptx-preview`）均在本地单文件 MCP App 沙箱内完成，无需上传论文到任何第三方云端。
- **精准划词引用（`Alt+Q`）**：支持在 PDF、Markdown、Word、Excel 单元格与 PPT 中划词引用，自动清理 PDF 换行连字符，以极简 1:1 胶囊（`文档名 · P1 · 关键词…`）精准附带**文件名 + 页码/章节/单元格坐标**挂入提问框。
- **Antigravity 旗舰体验 + 跨 MCP 宿主兼容**：在 Antigravity 里用满侧边栏面板、文件直开与提问框胶囊；在 Claude / ChatGPT / VS Code 等其他标准 SEP-1865 MCP Apps 宿主中也支持自动能力降级。
- **极简学术工作台**：全新三段式文件树（`文件树 | 本对话 | 最近`），支持多级原地展开、自动过滤系统与空壳目录、星标收藏常用论文目录、跨目录常驻多标签页，以及在 `⋯` 菜单中一键切换中/英双语。

---

## 核心能力

| 文档格式 | CitePane Free（MIT 开源免费版）能力 |
| :--- | :--- |
| **PDF 论文** (`.pdf`) | 本地高清 Canvas 渲染 + **内置离线中文/CJK CMap 与标准字体**（知网/学位论文与老式 IEEE PDF 不乱码）、**双栏划词防飞选锁**、**全文档跨页 `Ctrl+F` 搜索**（透明高亮零重影）、**原色 / 柔和深色模式**、PDF 目录大纲跳转、无闪屏缩放、自动清理英文断词并附带 `第 N 页 · 章节` 引用 |
| **Markdown / 文本** (`.md`, `.markdown`, `.mdx`, `.txt`) | 学术排版渲染 + **离线原生 MathML 数学公式渲染**（`$...$` 与 `$$...$$`）、`渲染 / 源码` 切换、标题大纲跳转、`Ctrl+F` 查找、按章节归属精准引用 |
| **Word 稿件** (`.docx`, `.doc`) | 高保真 `排版` 模式（含 **OMML 转 MathML 数学公式渲染**）、自动适配深浅主题的 `阅读` 模式（双模式均支持缩放）、标题大纲、打印/另存 PDF、旧版 `.doc` 自动转换 |
| **Excel / 数据表** (`.xlsx`, `.xls`, `.xlsm`, `.csv`, `.tsv`, `.ods`) | `样式 / 素表` 切换、列排序、行筛选、公式栏显示与 `Sheet!A1` 单元格一键引用、导出 CSV |
| **PowerPoint** (`.pptx`, `.ppt`) | `滚动 / 单页` 模式、演讲者备注面板、按页码引用 |
| **科研侧栏工作台** | 三段式极简文件树（`文件树 \| 本对话 \| 最近`）、多级目录原地展开、自动屏蔽系统/隐藏/空壳目录、星标收藏常用目录、筛选与路径粘贴合一输入栏、跨目录常驻多标签页（记住每篇页码与滚动位置） |

---

## 一键安装

### 环境要求

- **Node.js >= 22.0.0**

### 1. Google Antigravity — 10 秒零依赖安装（推荐：直接下载预打包 Release，免 `npm install`）

1. 前往 [GitHub Releases](https://github.com/YsherLab/citepane/releases/latest) 下载 **`CitePane-Free-v1.1.0.zip`** 并解压；
2. 在解压后的文件夹内运行一键安装脚本（全包仅 ~10 MB，无需 `node_modules`）：
   - **Windows（PowerShell）**：`.\scripts\install.ps1`
   - **macOS / Linux**：`bash scripts/install.sh`
3. 打开 **Antigravity → 插件管理（Customizations / Plugins）** 启用 **CitePane**，点击侧边栏 **`+`** 选择 **CitePane**（欢迎页可直接点「3 秒体验示例论文」快速上手！）。

### 2. 从源码安装（开发者）

**Windows（PowerShell）：**

```powershell
git clone https://github.com/YsherLab/citepane.git
cd citepane
.\scripts\install.ps1
```

**macOS / Linux：**

```bash
git clone https://github.com/YsherLab/citepane.git
cd citepane
bash scripts/install.sh
```

### 3. 其他支持 MCP Apps 的宿主（Claude / VS Code / 标准 SEP-1865 客户端）

先构建单文件 UI：

```bash
npm install
npm run build
```

然后在宿主 MCP 配置中加入（直接运行零依赖打包产物 `dist/server.mjs`，整包仅约 10 MB）：

```json
{
  "mcpServers": {
    "citepane": {
      "command": "node",
      "args": [
        "/你的路径/citepane/dist/server.mjs",
        "--data-dir=/你的路径/citepane-data"
      ]
    }
  }
}
```

---

## 跨宿主兼容性

CitePane 在握手时自动检测宿主能力并进行三级优雅降级：

1. **一级能力（`updateModelContext` — Antigravity 等完整宿主）**：直接将带出处标签的引用胶囊挂入提问框，输入问题后一并发送。
2. **二级能力（`message` — `app.sendMessage`）**：划词浮层自动显示「直接提问」，一键将结构化引文发进对话。
3. **三级通用降级**：自动复制带文件路径、页码和章节信息的标准 Markdown 引用块到剪贴板。

---

## CitePane Pro 学术进阶版

**CitePane Free** 将永久保持 MIT 开源免费，满足日常单文档阅读与单段文字引用。

如果你需要重度文献综述写作、多论文对比与高效科研沉淀，**CitePane Pro**（一次买断，采用 **Ed25519 离线签名授权码**，高校内网/离线环境照常使用）将解锁以下高阶工作流：

| 功能特性 | Free 开源版 | Pro 进阶版 |
| :--- | :---: | :---: |
| PDF / Markdown / Word（含公式）/ Excel / PPT 侧边栏阅读 | ✅ | ✅ |
| 三段式纯净文件树 + 跨目录常驻多标签页 | ✅ | ✅ |
| 单文档单段文字划词引用到提问框（`Alt+Q`） | ✅ | ✅ |
| 中英双语界面 + SEP-1865 跨宿主降级兼容 | ✅ | ✅ |
| **2.5× 高清 PDF 图表 / 公式框选引用（`Alt+S`）** — 双色高对比十字准星拉框即引，以多模态图片直连 AI | — | ✅ **v1.1 已上线** |
| **跨文献多段引用篮（持久保存）** — 同时从 3–5 篇论文与 Word 草稿攒最多 15 条文图引用一起对比提问 | — | ✅ **v1.1 已上线** |
| **7 天离线全功能试用 + Ed25519 离线买断激活码**（单人多设备，高校内网/断网可用） | — | ✅ **v1.1 已上线** |
| **Zotero 引文/BibTeX 联动 + 持久化高亮批注库/Obsidian 导出 + 科研快捷模板** *（v1.x 买家免费升级）* | — | 🔜 **v1.2 路线图** |

> **早鸟一次买断（含 v1.x 全部更新）**：内置 7 天全功能离线试用，满意再买断！前往 **[YsherLab 面包多创作者主页](https://mbd.pub/o/YsherLab)** 获取早鸟版，也欢迎 Star & Watch 仓库获取更新。

---

## 开源协议

MIT © [YsherLab](https://github.com/YsherLab)
