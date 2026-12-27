/**
 * Bilingual i18n dictionary (English & Simplified Chinese).
 * Automatically syncs with MCP host locale (hostContext.locale) and updates
 * both static & dynamic UI elements cleanly on runtime toggle.
 */

const MESSAGES = {
  en: {
    brandName: 'CitePane',
    toggleDrawer: 'Toggle Document Sidebar',
    moreMenuTitle: 'More Actions & Settings',
    langMenuLabel: 'Language: English → 中文',
    proBadge: 'Pro',
    proBadgeTitle: 'Explore CitePane Pro (Multi-Quote Basket, PDF Figure Clip, Zotero Sync)',
    pathGoTitle: 'Open path (Enter)',

    // PDF controls
    pdfOutline: 'Jump to PDF outline section',
    pdfPageInputTitle: 'Jump to page number',
    pdfPrevPage: 'Previous page',
    pdfNextPage: 'Next page',
    pdfFitWidth: 'Fit width (Ctrl+0)',
    pdfZoomOut: 'Zoom out (Ctrl+-)',
    pdfZoomIn: 'Zoom in (Ctrl++)',
    pdfThemeToDark: 'Switch PDF to Soft Dark Mode',
    pdfThemeToLight: 'Switch PDF to Original Light Mode',
    pdfRegionClipPro: 'Clip (Pro)',
    pdfRegionClipProTitle: 'CitePane Pro: box-select any PDF chart, figure, or formula block as a multimodal image quote',
    outlineLabel: (n) => `Outline (${n})`,

    // Markdown controls
    mdOutline: 'Jump to Markdown heading',
    mdToggleRaw: 'Raw',
    mdTogglePreview: 'Preview',

    // Word controls
    wordLayout: 'Layout',
    wordLayoutTitle: 'Fidelity Word page layout with OMML MathML equations',
    wordReader: 'Reader',
    wordReaderTitle: 'Clean distraction-free reader adapted to host theme',
    wordOutline: 'Jump to document heading',
    findInDoc: 'Find in document (Ctrl+F)',
    printPdf: 'Print / Save as PDF',
    wordStatsFmt: (pages, words, eqs) =>
      `${pages}p · ${words.toLocaleString()} words${eqs > 0 ? ` · ${eqs} eq` : ''}`,

    // Excel controls
    excelStyled: 'Styled',
    excelStyledTitle: 'Preserve OOXML colors, fonts, borders & merges',
    excelPlain: 'Plain',
    excelPlainTitle: 'Clean data table view',
    excelSearchPlaceholder: 'Filter rows...',
    excelCopyTable: 'Copy',
    excelExportCsv: 'CSV',
    excelLoadMore: 'Load more rows',
    excelStatsFmt: (rows, cols) => `${rows} rows × ${cols} cols`,
    excelFilterFmt: (matched, total) => `${matched} / ${total} rows`,
    excelMoreFmt: (shown, matched) => `Showing ${shown} of ${matched} rows`,
    toastExportedCsv: (name) => `Exported ${name}`,

    // PPT controls
    pptList: 'Scroll',
    pptSlide: 'Slide',
    pptNotes: 'Notes',
    pptNotesTitle: 'Speaker Notes',
    pptNotesHide: 'Hide',

    // Toolbar & Overflow Menu
    autoFollow: 'Auto-Follow File Changes',
    autoFollowOn: 'On',
    autoFollowOff: 'Off',
    openFile: 'Open',
    openFileTitle: 'Open a local PDF, Markdown, Word, Excel, or PowerPoint file',
    revealFile: 'Reveal in Explorer / Finder',
    openExternal: 'Open in System App',
    refreshFile: 'Reload Current File',
    quoteBtnTitle: 'Quote selection (or current file) to AI prompt (Alt+Q)',
    closeFile: 'Close Current Document',
    aboutProMenu: 'CitePane Pro Features',

    // Find bar
    findPlaceholder: 'Find across document... (Enter for next)',
    findPrev: 'Previous (Shift+Enter)',
    findNext: 'Next (Enter)',
    findClose: 'Close (Esc)',
    findSearching: 'Searching...',

    // Sibling bar
    sameDir: 'Folder:',
    restoreTabsTitle: 'Restore closed folder tabs',

    // Quote tray & Popover
    currentQuoteTitle: 'Active quote attached to AI prompt',
    clearQuoteTitle: 'Remove active quote from AI prompt',
    popQuoteToPrompt: 'Quote to Prompt',
    popQuoteToPromptTitle: 'Attach selection as a structured citation pill in your AI prompt (Alt+Q)',
    popSendToChat: 'Ask AI Now',
    popSendToChatTitle: 'Send this cited passage directly into the AI chat',
    popCopyQuote: 'Copy Citation',
    popCopyQuoteTitle: 'Copy passage with file name & page/section citation',
    cellQuote: 'Quote',
    cellCopy: 'Copy',
    addToBasketPro: '+ Pro',
    addToBasketProTitle: 'CitePane Pro: collect quotes across multiple papers in one cross-document basket',

    // Drawer
    drawerTabTree: 'Files',
    drawerTabConv: 'Chat',
    drawerTabRecent: 'Recent',
    drawerSearchPlaceholder: 'Filter files, or paste path + Enter...',
    clearSearchTitle: 'Clear filter (Esc)',
    placesMenuTitle: 'Quick places, drives & starred folders',
    placesSectionPinned: 'Starred Folders',
    placesSectionQuick: 'Quick Places',
    placesSectionDrives: 'Drives',
    placesShowAll: 'Show hidden / empty & .txt',
    placesShowAllOn: 'On',
    placesShowAllOff: 'Off',
    convHeaderLabel: 'Current chat',
    pinDirTitle: 'Star current folder for quick access',
    unpinDirTitle: 'Remove current folder from starred list',
    unpinItemTitle: 'Unpin folder',
    toastPinnedDir: (name) => `Starred folder: ${name}`,
    toastUnpinnedDir: (name) => `Removed star: ${name}`,
    focusFolderTitle: 'Open as root folder',
    refreshConvTitle: 'Refresh chat documents',
    recentHeaderLabel: 'Recently opened',
    removeRecentTitle: 'Remove from recent',
    clearRecent: 'Clear',
    noConvDocs: 'No supported documents in this chat yet',
    noRecentDocs: 'No recently opened documents yet',
    noFilterMatches: 'No matching files',
    emptyDir: 'No PDF / Markdown / Office files here',
    emptySubfolder: 'No supported files',
    quickDirs: {
      convDir: 'Chat Dir',
      projectDir: 'Project',
      desktop: 'Desktop',
      documents: 'Documents',
      downloads: 'Downloads',
      home: 'Home',
    },

    // Empty & states
    emptyTitle: 'Read Papers & Manuscripts Side-by-Side',
    emptySub: 'PDF papers (offline CJK & search), Markdown (LaTeX math), Word (OMML equations), Excel/CSV, PowerPoint',
    emptyTip: 'Select any passage to attach an exact page & section citation pill straight into your AI prompt (Alt+Q).',
    emptySampleBtn: 'Try Sample Paper (3s)',
    emptyDragHint: 'Browse local drives & folders in the left file tree, drop a file here, or paste a path (Ctrl+V).',
    loadingDoc: 'Loading document...',
    renderingPdf: 'Rendering PDF pages...',
    errorTitle: 'Unable to Preview Document',
    errorDismiss: 'Back',
    dragOverlay: 'Drop to open PDF / Markdown / Office file in CitePane',
    legacyPickHint: 'Legacy .doc/.ppt requires local server conversion — please open it via the Folder Drawer or paste its path.',
    unsupportedPickHint: 'Unsupported format. Supported: PDF, Markdown, Word, Excel/CSV, PowerPoint.',

    // Foreign conv notice
    foreignSwitch: 'Switch',
    foreignDismiss: 'Ignore',
    foreignUpdated: (conv, file) => `Background chat "${conv}" updated ${file}`,

    // Context & toasts
    pageLabel: (n) => `p. ${n}`,
    slideLabel: (n) => `Slide ${n}`,
    charsStat: (n) => `${n.toLocaleString()} chars`,
    quoteHeader: 'User quoted the following excerpt from CitePane:',
    quoteFieldFile: 'File',
    quoteFieldLoc: 'Location',
    quoteFieldExcerpt: 'Excerpt',
    quoteSourcePrefix: 'Source',
    quotePathPrefix: 'Path',
    toastQuotedPill: 'Attached citation pill to AI prompt — type your question!',
    toastQuotedSent: 'Sent cited passage to AI chat.',
    toastQuotedCopied: 'Host does not support prompt pills; copied formatted citation!',
    toastCopiedQuote: 'Copied formatted citation to clipboard.',
    toastClearedQuote: 'Cleared quote from AI prompt.',
    toastAutoSwitched: (name) => `Auto-switched to newer file: ${name}`,
    toastAutoReloaded: 'File changed on disk — reloaded automatically.',
    toastUnsupportedDrop: (types) => `No supported file path found in dropped data (${types || 'empty'})`,
    toastSampleLoaded: 'Sample paper ready — drag-select any sentence & click "Quote to Prompt"!',

    // Pro Modal
    proModalTitle: 'CitePane Pro — Academic Research Upgrade',
    proModalSubtitle: 'Free core stays MIT open-source forever. Upgrade to Pro for multi-paper synthesis:',
    proFeatures: [
      { title: 'Cross-Document Multi-Quote Basket', desc: 'Collect passages from 3–5 PDF papers & your Word draft at once and feed them together to AI.' },
      { title: 'PDF Figure & Equation Region Clip', desc: 'Box-select any chart, architecture diagram, or formula block as a multimodal image quote.' },
      { title: 'Zotero Citation & BibTeX Sync', desc: 'Auto-attach author, year, venue, DOI, and CiteKey to stop hallucinated references.' },
      { title: 'Persistent Highlights & Obsidian Export', desc: 'Save local highlights/notes across sessions and export Markdown literature notes in 1 click.' },
      { title: 'Academic Prompt Templates + Offline Ed25519 License', desc: '1-click reviewer critique, math verification, and offline license key for lab machines.' },
    ],
    proModalCta: 'View CitePane Pro & Early-Bird Pricing',
    proModalClose: 'Continue with Free',
  },
  zh: {
    brandName: 'CitePane',
    toggleDrawer: '展开 / 收起文档侧栏',
    moreMenuTitle: '更多操作与设置',
    langMenuLabel: '界面语言：简体中文 → EN',
    proBadge: 'Pro',
    proBadgeTitle: '了解 CitePane Pro（跨文献引用篮、PDF 图表框选、Zotero 联动）',
    pathGoTitle: '打开路径 (回车)',

    // PDF controls
    pdfOutline: 'PDF 目录大纲跳转',
    pdfPageInputTitle: '输入页码回车跳转',
    pdfPrevPage: '上一页',
    pdfNextPage: '下一页',
    pdfFitWidth: '自适应宽度 (Ctrl+0)',
    pdfZoomOut: '缩小 (Ctrl+-)',
    pdfZoomIn: '放大 (Ctrl++)',
    pdfThemeToDark: '切换 PDF 为柔和深色模式',
    pdfThemeToLight: '切换 PDF 为原色浅色模式',
    pdfRegionClipPro: '框选 (Pro)',
    pdfRegionClipProTitle: 'CitePane Pro：拉框截取 PDF 中的实验图表或公式块，作为多模态图片引用挂入提问框',
    outlineLabel: (n) => `目录 (${n})`,

    // Markdown controls
    mdOutline: 'Markdown 标题大纲跳转',
    mdToggleRaw: '源码',
    mdTogglePreview: '渲染',

    // Word controls
    wordLayout: '排版',
    wordLayoutTitle: '高保真还原 Word 排版与 OMML 数学公式',
    wordReader: '阅读',
    wordReaderTitle: '自动适配深浅主题的清爽阅读模式',
    wordOutline: '文档标题大纲跳转',
    findInDoc: '全文档查找 (Ctrl+F)',
    printPdf: '打印 / 另存为 PDF',
    wordStatsFmt: (pages, words, eqs) =>
      `${pages} 页 · ${words.toLocaleString()} 字${eqs > 0 ? ` · ${eqs} 公式` : ''}`,

    // Excel controls
    excelStyled: '样式',
    excelStyledTitle: '还原 Excel 底色、字体、边框与合并单元格',
    excelPlain: '素表',
    excelPlainTitle: '简洁纯数据表格视图',
    excelSearchPlaceholder: '筛选行...',
    excelCopyTable: '复制',
    excelExportCsv: 'CSV',
    excelLoadMore: '加载更多行',
    excelStatsFmt: (rows, cols) => `${rows} 行 × ${cols} 列`,
    excelFilterFmt: (matched, total) => `${matched} / ${total} 行`,
    excelMoreFmt: (shown, matched) => `当前显示前 ${shown} 行，共 ${matched} 行`,
    toastExportedCsv: (name) => `已导出 ${name}`,

    // PPT controls
    pptList: '滚动',
    pptSlide: '单页',
    pptNotes: '备注',
    pptNotesTitle: '演讲者备注',
    pptNotesHide: '收起',

    // Toolbar & Overflow Menu
    autoFollow: '自动跟随文件更新',
    autoFollowOn: '已开',
    autoFollowOff: '已关',
    openFile: '打开',
    openFileTitle: '打开本地 PDF / Markdown / Word / Excel / PPT 文件',
    revealFile: '在资源管理器 / Finder 中定位',
    openExternal: '用系统默认软件打开',
    refreshFile: '重新加载当前文档',
    quoteBtnTitle: '将选中内容（或当前文件）引用到提问框 (Alt+Q)',
    closeFile: '关闭当前文档',
    aboutProMenu: '了解 CitePane Pro 进阶版',

    // Find bar
    findPlaceholder: '跨页全文档查找... (Enter 下一个)',
    findPrev: '上一个 (Shift+Enter)',
    findNext: '下一个 (Enter)',
    findClose: '关闭查找 (Esc)',
    findSearching: '检索中...',

    // Sibling bar
    sameDir: '同目录:',
    restoreTabsTitle: '恢复已关闭的同目录标签',

    // Quote tray & Popover
    currentQuoteTitle: '已挂入 AI 提问框的引用片段',
    clearQuoteTitle: '从提问框中清除当前引用',
    popQuoteToPrompt: '引用到提问框',
    popQuoteToPromptTitle: '将选中内容作为带页码出处的引用胶囊挂入提问框 (Alt+Q)',
    popSendToChat: '直接提问',
    popSendToChatTitle: '将引用片段直接发送到 AI 对话',
    popCopyQuote: '复制引用',
    popCopyQuoteTitle: '复制带文件名与页码/章节出处的格式化引文',
    cellQuote: '引用',
    cellCopy: '复制',
    addToBasketPro: '+ Pro',
    addToBasketProTitle: 'CitePane Pro：跨多篇论文与 Word 草稿攒多段引用一起对比提问',

    // Drawer
    drawerTabTree: '文件树',
    drawerTabConv: '本对话',
    drawerTabRecent: '最近',
    drawerSearchPlaceholder: '筛选文件名，或粘贴路径回车...',
    clearSearchTitle: '清空输入 (Esc)',
    placesMenuTitle: '切换快捷位置、磁盘与收藏目录',
    placesSectionPinned: '收藏目录',
    placesSectionQuick: '快捷位置',
    placesSectionDrives: '磁盘',
    placesShowAll: '显示隐藏/空目录与 .txt',
    placesShowAllOn: '已开',
    placesShowAllOff: '已关',
    convHeaderLabel: '当前对话',
    pinDirTitle: '收藏当前目录',
    unpinDirTitle: '取消收藏当前目录',
    unpinItemTitle: '取消收藏',
    toastPinnedDir: (name) => `已收藏目录：${name}`,
    toastUnpinnedDir: (name) => `已取消收藏：${name}`,
    focusFolderTitle: '进入此目录',
    refreshConvTitle: '刷新本对话文档',
    recentHeaderLabel: '最近打开的文档',
    removeRecentTitle: '从最近列表移除',
    clearRecent: '清空',
    noConvDocs: '本对话暂未出现支持的文档',
    noRecentDocs: '暂无最近查看的文档',
    noFilterMatches: '没有匹配的文件',
    emptyDir: '当前目录没有 PDF / Markdown / Office 文件',
    emptySubfolder: '无支持的文档',
    quickDirs: {
      convDir: '对话目录',
      projectDir: '项目目录',
      desktop: '桌面',
      documents: '文档',
      downloads: '下载',
      home: '主目录',
    },

    // Empty & states
    emptyTitle: '侧边栏论文精读与精准引用',
    emptySub: '支持 PDF 论文（离线中文/跨页检索）、Markdown（含公式）、Word（OMML 公式）、Excel 与 PPT',
    emptyTip: '阅读时直接划词，一键将带页码和章节出处的引用胶囊挂进 AI 提问框（快捷键 Alt+Q）。',
    emptySampleBtn: '3 秒体验示例论文',
    emptyDragHint: '在左侧文件树中浏览并点开本机任意文件，或直接拖入文件 / Ctrl+V 粘贴路径。',
    loadingDoc: '正在加载文档...',
    renderingPdf: '正在渲染 PDF 页面...',
    errorTitle: '无法预览该文档',
    errorDismiss: '返回',
    dragOverlay: '松开即可在 CitePane 中预览 PDF / Markdown / Office 文档',
    legacyPickHint: '旧版 .doc/.ppt 需要本地服务端自动转换，请通过左侧文件目录或粘贴路径打开。',
    unsupportedPickHint: '不支持的文件格式，支持 PDF / Markdown / Word / Excel / PPT。',

    // Foreign conv notice
    foreignSwitch: '切换查看',
    foreignDismiss: '忽略',
    foreignUpdated: (conv, file) => `后台对话「${conv}」更新了 ${file}`,

    // Context & toasts
    pageLabel: (n) => `第 ${n} 页`,
    slideLabel: (n) => `第 ${n} 页`,
    charsStat: (n) => `约 ${n.toLocaleString()} 字`,
    quoteHeader: '用户在 CitePane 侧边栏引用了以下内容：',
    quoteFieldFile: '文件',
    quoteFieldLoc: '位置',
    quoteFieldExcerpt: '引用摘录',
    quoteSourcePrefix: '来源',
    quotePathPrefix: '路径',
    toastQuotedPill: '已挂入提问框引用胶囊 — 直接输入问题即可！',
    toastQuotedSent: '已将引用片段直接发送至对话。',
    toastQuotedCopied: '当前宿主不支持引用胶囊，已为你复制带出处的引用文本！',
    toastCopiedQuote: '已复制带文件与位置信息的引用文本。',
    toastClearedQuote: '已清除提问框中的引用。',
    toastAutoSwitched: (name) => `已自动切换到新文档: ${name}`,
    toastAutoReloaded: '文档已更新，已自动刷新。',
    toastUnsupportedDrop: (types) => `未从拖拽内容中识别到受支持的文件路径 (${types || '无数据'})`,
    toastSampleLoaded: '示例论文已加载 — 划选任意句子并点击「引用到提问框」试试看！',

    // Pro Modal
    proModalTitle: 'CitePane Pro — 学术科研进阶版',
    proModalSubtitle: '基础核心版永久 MIT 开源免费；升级 Pro 解锁重度论文精读与综述写作工作流：',
    proFeatures: [
      { title: '跨文献多段引用篮', desc: '同时从 3–5 篇 PDF 论文与自己的 Word 草稿中攒多条引文，一键发给 AI 对比分析。' },
      { title: 'PDF 图表与公式框选截图引用', desc: '鼠标拉框直接截取复杂实验图、架构图或公式块，作为多模态图片引用送入提问框。' },
      { title: 'Zotero 引文元数据与 BibTeX 联动', desc: '自动附带作者、年份、期刊、DOI 与 CiteKey，彻底杜绝 AI 编造参考文献。' },
      { title: '本地持久化高亮批注库 & Obsidian 导出', desc: '跨会话保存高亮笔记，一键导出带精确页码回链的 Markdown 文献卡片。' },
      { title: '科研快捷提问模板 + 离线 Ed25519 授权码', desc: '一键审稿挑刺、公式核查，支持高校内网/离线环境个人多设备激活。' },
    ],
    proModalCta: '查看 CitePane Pro 与早鸟优惠',
    proModalClose: '继续使用免费版',
  },
};

let currentLocale = 'en';

export function detectInitialLocale(hostLocale = '') {
  const raw = String(hostLocale || navigator.language || 'en').toLowerCase();
  currentLocale = raw.startsWith('zh') ? 'zh' : 'en';
  return currentLocale;
}

export function getLocale() {
  return currentLocale;
}

export function setLocale(loc) {
  currentLocale = loc === 'zh' ? 'zh' : 'en';
  return currentLocale;
}

export function toggleLocale() {
  return setLocale(currentLocale === 'zh' ? 'en' : 'zh');
}

export function t(key, ...args) {
  const dict = MESSAGES[currentLocale] || MESSAGES.en;
  const val = key.split('.').reduce((acc, part) => (acc ? acc[part] : undefined), dict);
  if (typeof val === 'function') return val(...args);
  if (val !== undefined) return val;
  const fallback = key.split('.').reduce((acc, part) => (acc ? acc[part] : undefined), MESSAGES.en);
  if (typeof fallback === 'function') return fallback(...args);
  return fallback !== undefined ? fallback : key;
}
