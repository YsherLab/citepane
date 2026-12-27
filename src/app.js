import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps';
import * as docxPreview from 'docx-preview';
import mammoth from 'mammoth/mammoth.browser.min.js';
import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import { init as initPptxPreview } from 'pptx-preview';
import {
  parseXlsxStyles,
  applyExcelCellStyle,
  renderRichTextToCell,
  applyFontToElement,
} from './xlsx-styles.js';
import {
  preprocessDocxOmml,
  hydrateOmmlPlaceholders,
  sanitizeDocxDom,
  chunkDocxArticles,
  extractWordOutlineAndStats,
  mimeForImagePath,
} from './omml.js';
import { CitePanePdfViewer, cleanPdfSelectionText } from './pdf-viewer.js';
import { renderMarkdownDocument, getMarkdownLocationForNode } from './md-viewer.js';
import { detectInitialLocale, getLocale, toggleLocale, t } from './i18n.js';
import { updateEditionState, getEdition, hasProFeature, getProHook } from './pro-hooks.js';
import { initProFrontend } from './pro-bootstrap.js';

window.addEventListener('error', (e) => {
  const el = document.getElementById('error-state');
  const msg = document.getElementById('error-message');
  if (el && msg) {
    msg.textContent = `Runtime error: ${e.message || e.error}`;
    el.classList.remove('hidden');
  }
});
window.addEventListener('unhandledrejection', (e) => {
  const el = document.getElementById('error-state');
  const msg = document.getElementById('error-message');
  if (el && msg) {
    msg.textContent = `Async error: ${e.reason?.message || e.reason}`;
    el.classList.remove('hidden');
  }
});

const app = new App({ name: 'CitePane', version: '1.1.0' }, {});

const $ = (id) => document.getElementById(id);
const els = {
  btnDrawer: $('btn-drawer'),
  drawer: $('browser-drawer'),
  tabDrawerTree: $('tab-drawer-tree'),
  tabDrawerConv: $('tab-drawer-conv'),
  tabDrawerRecent: $('tab-drawer-recent'),
  convDocCount: $('conv-doc-count'),
  recentCount: $('recent-count'),
  pathForm: $('path-form'),
  pathInput: $('path-input'),
  btnSearchClear: $('btn-search-clear'),
  paneTree: $('drawer-pane-tree'),
  paneConv: $('drawer-pane-conv'),
  paneRecent: $('drawer-pane-recent'),
  btnPlacesMenu: $('btn-places-menu'),
  placesMenu: $('places-menu'),
  treeBreadcrumbs: $('tree-breadcrumbs'),
  btnPinDir: $('btn-pin-dir'),
  dirList: $('dir-list'),
  convTitleLabel: $('conv-title-label'),
  btnRefreshConv: $('btn-refresh-conv'),
  convDocList: $('conv-doc-list'),
  btnClearRecent: $('btn-clear-recent'),
  recentList: $('recent-list'),

  filePill: $('file-pill'),
  fileBadge: $('file-badge'),
  fileName: $('file-name'),
  fileMeta: $('file-meta'),
  brandTitle: $('brand-title'),

  // Overflow menu
  btnMoreMenu: $('btn-more-menu'),
  moreMenu: $('more-menu'),
  menuAutoFollow: $('menu-auto-follow'),
  menuLiveDot: $('menu-live-dot'),
  menuAutoFollowState: $('menu-auto-follow-state'),
  menuLang: $('menu-lang'),
  menuFileSep: $('menu-file-sep'),
  menuPrint: $('menu-print'),
  menuRefresh: $('menu-refresh'),
  menuReveal: $('menu-reveal'),
  menuOpenExt: $('menu-open-ext'),
  menuPro: $('menu-pro'),

  // Subbar + controls
  docSubbar: $('doc-subbar'),
  pdfControls: $('pdf-controls'),
  pdfOutline: $('pdf-outline'),
  btnPdfPrev: $('btn-pdf-prev'),
  pdfPageInput: $('pdf-page-input'),
  pdfPageTotal: $('pdf-page-total'),
  btnPdfNext: $('btn-pdf-next'),
  btnPdfZoomOut: $('btn-pdf-zoom-out'),
  btnPdfZoomFit: $('btn-pdf-zoom-fit'),
  btnPdfZoomIn: $('btn-pdf-zoom-in'),
  btnPdfTheme: $('btn-pdf-theme'),
  iconPdfMoon: $('icon-pdf-moon'),
  iconPdfSun: $('icon-pdf-sun'),
  btnPdfFind: $('btn-pdf-find'),
  btnPdfRegionClip: $('btn-pdf-region-clip'),

  mdControls: $('md-controls'),
  btnMdPreview: $('btn-md-preview'),
  btnMdRaw: $('btn-md-raw'),
  mdOutline: $('md-outline'),
  mdStats: $('md-stats'),
  btnMdFind: $('btn-md-find'),

  wordControls: $('word-controls'),
  btnWordLayout: $('btn-word-layout'),
  btnWordReader: $('btn-word-reader'),
  wordOutline: $('word-outline'),
  wordStats: $('word-stats'),
  btnWordZoomOut: $('btn-word-zoom-out'),
  btnWordZoomFit: $('btn-word-zoom-fit'),
  btnWordZoomIn: $('btn-word-zoom-in'),
  btnWordFind: $('btn-word-find'),

  excelControls: $('excel-controls'),
  btnExcelStyled: $('btn-excel-styled'),
  btnExcelPlain: $('btn-excel-plain'),
  btnExcelZoomOut: $('btn-excel-zoom-out'),
  btnExcelZoomFit: $('btn-excel-zoom-fit'),
  btnExcelZoomIn: $('btn-excel-zoom-in'),
  excelSearch: $('excel-search'),
  excelStats: $('excel-stats'),
  btnExcelCopy: $('btn-excel-copy'),
  btnExcelExport: $('btn-excel-export'),

  pptControls: $('ppt-controls'),
  btnPptList: $('btn-ppt-list'),
  btnPptSlide: $('btn-ppt-slide'),
  pptPager: $('ppt-pager'),
  btnPptPrev: $('btn-ppt-prev'),
  pptPageLabel: $('ppt-page-label'),
  btnPptNext: $('btn-ppt-next'),
  btnPptZoomOut: $('btn-ppt-zoom-out'),
  btnPptZoomFit: $('btn-ppt-zoom-fit'),
  btnPptZoomIn: $('btn-ppt-zoom-in'),
  btnPptNotes: $('btn-ppt-notes'),
  pptNotesPanel: $('ppt-notes-panel'),
  pptNotesTitle: $('ppt-notes-title'),
  pptNotesBody: $('ppt-notes-body'),
  btnPptNotesClose: $('btn-ppt-notes-close'),

  findBar: $('find-bar'),
  findInput: $('find-input'),
  findCount: $('find-count'),
  btnFindPrev: $('btn-find-prev'),
  btnFindNext: $('btn-find-next'),
  btnFindClose: $('btn-find-close'),

  btnProBadge: $('btn-pro-badge'),
  btnCloseCurrent: $('btn-close-current'),

  excelFormulaBar: $('excel-formula-bar'),
  excelCellRef: $('excel-cell-ref'),
  excelCellVal: $('excel-cell-val'),
  btnQuoteCell: $('btn-quote-cell'),
  btnCopyCell: $('btn-copy-cell'),

  siblingBar: $('sibling-bar'),
  siblingTabs: $('sibling-tabs'),
  btnRestoreTabs: $('btn-restore-tabs'),

  quoteTray: $('quote-tray'),
  quoteTrayList: $('quote-tray-list'),
  btnBasketPro: $('btn-basket-pro'),

  foreignNotice: $('foreign-notice'),
  foreignNoticeText: $('foreign-notice-text'),
  btnForeignSwitch: $('btn-foreign-switch'),
  btnForeignDismiss: $('btn-foreign-dismiss'),

  emptyState: $('empty-state'),
  btnEmptySample: $('btn-empty-sample'),
  loadingState: $('loading-state'),
  loadingText: $('loading-text'),
  errorState: $('error-state'),
  errorMessage: $('error-message'),
  btnErrorDismiss: $('btn-error-dismiss'),

  pdfView: $('pdf-view'),
  pdfPagesHost: $('pdf-pages-host'),
  mdView: $('md-view'),
  mdPreviewHost: $('md-preview-host'),
  mdRawHost: $('md-raw-host'),
  wordView: $('word-view'),
  wordLayoutHost: $('word-layout-host'),
  wordReaderHost: $('word-reader-host'),
  excelView: $('excel-view'),
  excelGridWrap: $('excel-grid-wrap'),
  excelMoreBar: $('excel-more-bar'),
  excelMoreInfo: $('excel-more-info'),
  btnExcelMore: $('btn-excel-more'),
  excelTabs: $('excel-tabs'),
  pptView: $('ppt-view'),
  pptStageHost: $('ppt-stage-host'),

  dragOverlay: $('drag-overlay'),
  selectionPopover: $('selection-popover'),
  btnPopQuote: $('btn-pop-quote'),
  btnPopSend: $('btn-pop-send'),
  btnPopCopy: $('btn-pop-copy'),

  proModal: $('pro-modal'),
  proFeatureList: $('pro-feature-list'),
  btnProModalX: $('btn-pro-modal-x'),
  btnProModalCta: $('btn-pro-modal-cta'),
  btnProModalClose: $('btn-pro-modal-close'),
  toast: $('toast'),
};

const state = {
  connected: false,
  canUpdateContext: false,
  canSendMessage: false,
  canOpenLinks: false,
  autoFollow: true,
  isBusy: false,
  currentFile: null,
  currentDir: '',
  parentDir: null,
  drawerTab: 'tree',        // 'tree' | 'conv' | 'recent'
  drawerFilter: '',
  treeShowAll: false,       // Academic mode hides system/hidden/empty dirs & .txt by default
  quickDirs: [],
  pinnedDirs: [],           // User-starred favorite directories [{ path, name }]
  dirCache: new Map(),      // lowerPath -> directory listing
  expandedDirs: new Set(),  // lowerPath of in-place expanded subfolders
  loadingDirs: new Set(),   // lowerPath currently loading via RPC
  recent: [],
  conversation: null,
  boundConversationId: '',
  pendingForeignPayload: null,
  conversations: [],
  conversationDocs: [],
  transcriptMtimeMs: 0,
  openTabs: [],          // True persistent cross-directory open tabs
  closedTabStack: [],    // Recently closed tabs for ↺ restore (like Ctrl+Shift+T)
  viewPositions: new Map(), // filePath(lower) -> { pdfPage, scrollTop }
  latestDirMtimeMs: 0,

  // PDF
  pdfOutlineItems: [],

  // Markdown
  mdMode: 'preview',
  mdHeadings: [],
  mdCharCount: 0,

  // Word
  wordMode: 'layout',
  wordZoom: 1,
  wordAutoFit: true,
  wordHeadings: [],
  wordMetaStats: null, // { pages, wordsApprox, eqs }

  // Excel
  workbook: null,
  excelStyles: null,
  excelStyledMode: true,
  excelZoom: 1,
  activeSheet: '',
  excelFilter: '',
  excelRowLimit: 500,
  excelSortCol: -1,
  excelSortDir: 0,
  selectedCellText: '',
  selectedCellAddr: '',
  selectedCellSheet: '',

  // PPT
  pptMode: 'list',
  pptxPreviewer: null,
  pptSlideCount: 0,
  pptCurrentIndex: 0,
  pptZoom: 1,
  pptNotes: [],
  pptShowNotes: false,

  // Quotes
  quotedItems: [],
  lastSelection: null,

  // Find (DOM hits for Word/MD; cross-page matches for PDF)
  findMatches: [],
  pdfFindMatches: [],
  findIndex: -1,

  lastFileEntrypointUri: '',
};

// Dedicated PDF viewer wired to offline MCP CMap/StandardFont loader
const pdfViewer = new CitePanePdfViewer({
  host: els.pdfPagesHost,
  loadAsset: async (kind, name) => {
    const res = await callServer('app_load_pdf_asset', { kind, name });
    if (!res?.base64) throw new Error(`Missing PDF asset ${kind}/${name}`);
    return res.base64;
  },
  onPageChange: (cur, total) => {
    els.pdfPageInput.value = String(cur);
    els.pdfPageInput.max = String(total || 1);
    els.pdfPageTotal.textContent = `/ ${total || 1}`;
    els.btnPdfPrev.disabled = cur <= 1;
    els.btnPdfNext.disabled = cur >= total;
  },
  onOutlineLoaded: (items) => {
    state.pdfOutlineItems = items || [];
    renderPdfOutlineSelect();
  },
  onStats: ({ scale }) => {
    els.btnPdfZoomFit.textContent = `${Math.round((scale || 1) * 100)}%`;
  },
});

function renderPdfOutlineSelect() {
  const items = state.pdfOutlineItems || [];
  els.pdfOutline.innerHTML = '';
  if (!items.length) {
    els.pdfOutline.classList.add('hidden');
    return;
  }
  const ph = document.createElement('option');
  ph.value = '';
  ph.textContent = t('outlineLabel', items.length);
  els.pdfOutline.appendChild(ph);
  for (const item of items) {
    const opt = document.createElement('option');
    opt.value = String(item.pageNum);
    const indent = item.level > 1 ? '\u00A0\u00A0'.repeat(Math.min(item.level - 1, 2)) : '';
    opt.textContent = `${indent}${item.title} (${item.pageNum})`;
    els.pdfOutline.appendChild(opt);
  }
  els.pdfOutline.classList.remove('hidden');
}

function updatePdfThemeButton() {
  const isDark = pdfViewer.readingTheme === 'dark';
  els.btnPdfTheme.classList.toggle('active', isDark);
  els.iconPdfMoon.classList.toggle('hidden', isDark);
  els.iconPdfSun.classList.toggle('hidden', !isDark);
  els.btnPdfTheme.title = isDark ? t('pdfThemeToLight') : t('pdfThemeToDark');
}

function updateAutoFollowMenu() {
  els.menuLiveDot.classList.toggle('on', state.autoFollow);
  els.menuAutoFollowState.textContent = state.autoFollow ? t('autoFollowOn') : t('autoFollowOff');
}

// ---------- i18n Reactivity (refreshes BOTH static AND dynamic open-doc strings!) ----------
function applyI18n() {
  const loc = getLocale();
  document.documentElement.lang = loc === 'zh' ? 'zh-CN' : 'en';

  for (const el of document.querySelectorAll('[data-i18n]')) {
    const key = el.getAttribute('data-i18n');
    const val = t(key);
    if (typeof val === 'string') el.textContent = val;
  }
  for (const el of document.querySelectorAll('[data-i18n-title]')) {
    const key = el.getAttribute('data-i18n-title');
    const val = t(key);
    if (typeof val === 'string') el.title = val;
  }
  for (const el of document.querySelectorAll('[data-i18n-placeholder]')) {
    const key = el.getAttribute('data-i18n-placeholder');
    const val = t(key);
    if (typeof val === 'string') el.placeholder = val;
  }

  updateAutoFollowMenu();
  updatePdfThemeButton();
  renderProModalFeatures();
  renderPlacesMenu();
  updatePinDirButton();
  renderFileTree();
  renderConversationDocs();
  renderRecent();
  renderSiblings();
  renderQuoteTray();

  // Refresh dynamic open-document controls cleanly on language switch (P2 fix)
  if (state.currentFile?.category === 'pdf') renderPdfOutlineSelect();
  if (state.currentFile?.category === 'markdown') {
    populateMdOutline(state.mdHeadings);
    els.mdStats.textContent = t('charsStat', state.mdCharCount);
  }
  if (state.currentFile?.category === 'word') {
    populateWordOutline(state.wordHeadings);
    if (state.wordMetaStats) {
      const { pages, wordsApprox, eqs } = state.wordMetaStats;
      els.wordStats.textContent =
        state.wordMode === 'layout'
          ? t('wordStatsFmt', pages, wordsApprox, eqs)
          : t('charsStat', wordsApprox);
    }
  }
  if (state.currentFile?.category === 'excel' && state.workbook) renderActiveSheet();
  if (state.currentFile?.category === 'ppt' && state.pptShowNotes) renderPptNotes();
  getProHook('onEditionChanged')?.(getEdition());
}

function renderProModalFeatures() {
  const feats = t('proFeatures');
  if (!Array.isArray(feats)) return;
  els.proFeatureList.innerHTML = '';
  for (const f of feats) {
    const li = document.createElement('li');
    li.innerHTML = `<div class="pro-feat-title"></div><div class="pro-feat-desc"></div>`;
    li.querySelector('.pro-feat-title').textContent = f.title;
    li.querySelector('.pro-feat-desc').textContent = f.desc;
    els.proFeatureList.appendChild(li);
  }
}

function openProModal() {
  closeMoreMenu();
  const customOpen = getProHook('openProModal');
  if (customOpen) {
    customOpen();
    return;
  }
  renderProModalFeatures();
  els.proModal.classList.remove('hidden');
}
function closeProModal() {
  els.proModal.classList.add('hidden');
}

function toggleMoreMenu(force) {
  const show = typeof force === 'boolean' ? force : els.moreMenu.classList.contains('hidden');
  els.moreMenu.classList.toggle('hidden', !show);
  els.btnMoreMenu.setAttribute('aria-expanded', String(show));
}
function closeMoreMenu() {
  toggleMoreMenu(false);
}

// ---------- Helpers ----------
let toastTimer = null;
function showToast(msg) {
  els.toast.textContent = msg;
  els.toast.classList.remove('hidden');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => els.toast.classList.add('hidden'), 2600);
}

function formatSize(bytes) {
  if (!bytes && bytes !== 0) return '';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / 1024 / 1024).toFixed(2)} MB`;
}

function badgeLetter(category) {
  if (category === 'pdf') return 'PDF';
  if (category === 'markdown') return 'MD';
  if (category === 'word') return 'W';
  if (category === 'excel') return 'X';
  if (category === 'ppt') return 'P';
  return 'F';
}

function getCategoryFromName(name) {
  const lower = String(name || '').toLowerCase();
  if (lower.endsWith('.pdf')) return 'pdf';
  if (lower.endsWith('.md') || lower.endsWith('.markdown') || lower.endsWith('.mdx') || lower.endsWith('.txt')) {
    return 'markdown';
  }
  if (lower.endsWith('.docx') || lower.endsWith('.doc')) return 'word';
  if (
    lower.endsWith('.xlsx') ||
    lower.endsWith('.xls') ||
    lower.endsWith('.xlsm') ||
    lower.endsWith('.csv') ||
    lower.endsWith('.tsv') ||
    lower.endsWith('.ods')
  ) {
    return 'excel';
  }
  if (lower.endsWith('.pptx') || lower.endsWith('.ppt')) return 'ppt';
  return null;
}

function base64ToArrayBuffer(b64) {
  const binary = atob(b64);
  const len = binary.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) bytes[i] = binary.charCodeAt(i);
  return bytes.buffer;
}

function setLoading(visible, text) {
  els.loadingText.textContent = text || t('loadingDoc');
  els.loadingState.classList.toggle('hidden', !visible);
}

function showError(msg) {
  setLoading(false);
  hideAllViews();
  els.errorMessage.textContent = msg || 'Unknown error';
  els.errorState.classList.remove('hidden');
}

function hideAllViews() {
  els.emptyState.classList.add('hidden');
  els.errorState.classList.add('hidden');
  els.docSubbar.classList.add('hidden');
  els.pdfView.classList.add('hidden');
  els.mdView.classList.add('hidden');
  els.wordView.classList.add('hidden');
  els.excelView.classList.add('hidden');
  els.pptView.classList.add('hidden');
  els.pdfControls.classList.add('hidden');
  els.mdControls.classList.add('hidden');
  els.wordControls.classList.add('hidden');
  els.excelControls.classList.add('hidden');
  els.pptControls.classList.add('hidden');
}

function setDrawerOpen(open) {
  els.drawer.classList.toggle('collapsed', !open);
  els.btnDrawer.classList.toggle('active', open);
  if (!open) {
    closePlacesMenu();
    return;
  }
  syncDrawerTabsUi();
  if (state.drawerTab === 'tree') {
    ensureActiveFileRevealedInTree().catch(() => {});
  }
}

function syncProBadgeVisibility() {
  const customSync = getProHook('syncProBadge');
  if (customSync) {
    customSync();
    return;
  }
  const isPro = getEdition().edition === 'pro' && getEdition().licensed;
  // Immersive reading: hide Pro pill in top bar while a document is open
  els.btnProBadge.classList.toggle('hidden', isPro || Boolean(state.currentFile));
}

function updateHeaderForFile(file) {
  if (!file) {
    els.filePill.classList.add('hidden');
    els.brandTitle.classList.remove('hidden');
    els.btnCloseCurrent.classList.add('hidden');
    els.menuFileSep.classList.add('hidden');
    els.menuPrint.classList.add('hidden');
    els.menuRefresh.classList.add('hidden');
    els.menuReveal.classList.add('hidden');
    els.menuOpenExt.classList.add('hidden');
    syncProBadgeVisibility();
    return;
  }
  els.brandTitle.classList.add('hidden');
  els.filePill.classList.remove('hidden');
  els.fileBadge.textContent = badgeLetter(file.category);
  els.fileBadge.className = `type-badge ${file.category}`;
  els.fileName.textContent = file.fileName;
  els.fileName.title = file.filePath || file.fileName;
  els.fileMeta.textContent = formatSize(file.size);

  const hasLocal = Boolean(file.filePath);
  const isWord = file.category === 'word';
  els.menuFileSep.classList.toggle('hidden', !hasLocal && !isWord);
  els.menuPrint.classList.toggle('hidden', !isWord);
  els.menuRefresh.classList.toggle('hidden', !hasLocal);
  els.menuReveal.classList.toggle('hidden', !hasLocal);
  els.menuOpenExt.classList.toggle('hidden', !hasLocal);
  els.btnCloseCurrent.classList.remove('hidden');
  syncProBadgeVisibility();
}

function formatRelTime(isoStr) {
  if (!isoStr) return '';
  const ts = Date.parse(isoStr);
  if (!ts) return '';
  const diffSec = Math.max(0, Math.floor((Date.now() - ts) / 1000));
  const zh = getLocale() === 'zh';
  if (diffSec < 60) return zh ? '刚刚' : 'now';
  if (diffSec < 3600) return zh ? `${Math.floor(diffSec / 60)}分钟前` : `${Math.floor(diffSec / 60)}m`;
  if (diffSec < 86400) return zh ? `${Math.floor(diffSec / 3600)}小时前` : `${Math.floor(diffSec / 3600)}h`;
  const d = new Date(ts);
  return `${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

// ---------- Redesigned 3-Tab Hierarchical File Tree Drawer ----------
const SVG_CHEVRON =
  '<svg width="10" height="10" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"><polyline points="9 18 15 12 9 6"/></svg>';
const SVG_FOLDER_CLOSED =
  '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"/></svg>';
const SVG_FOLDER_OPEN =
  '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M2 6a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2v1H2V6z"/><path d="M2 10h20l-1.8 8.4A2 2 0 0 1 18.25 20H5.75a2 2 0 0 1-1.95-1.6L2 10z"/></svg>';
const SVG_STAR_SM =
  '<svg width="12" height="12" viewBox="0 0 24 24" fill="currentColor" stroke="currentColor" stroke-width="1.6"><polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2"/></svg>';

function syncDrawerTabsUi() {
  const tab = state.drawerTab || 'tree';
  els.tabDrawerTree.classList.toggle('active', tab === 'tree');
  els.tabDrawerConv.classList.toggle('active', tab === 'conv');
  els.tabDrawerRecent.classList.toggle('active', tab === 'recent');
  els.tabDrawerTree.setAttribute('aria-selected', String(tab === 'tree'));
  els.tabDrawerConv.setAttribute('aria-selected', String(tab === 'conv'));
  els.tabDrawerRecent.setAttribute('aria-selected', String(tab === 'recent'));
  els.paneTree.classList.toggle('hidden', tab !== 'tree');
  els.paneConv.classList.toggle('hidden', tab !== 'conv');
  els.paneRecent.classList.toggle('hidden', tab !== 'recent');
}

function setDrawerTab(tab) {
  if (!['tree', 'conv', 'recent'].includes(tab)) return;
  state.drawerTab = tab;
  closePlacesMenu();
  syncDrawerTabsUi();
  if (tab === 'tree') renderFileTree();
  else if (tab === 'conv') renderConversationDocs();
  else renderRecent();
}

function isLikelyPathInput(raw) {
  const s = String(raw || '').trim().replace(/^["']|["']$/g, '');
  if (!s) return false;
  return (
    /^file:\/\//i.test(s) ||
    /^@\[/.test(s) ||
    /^[A-Za-z]:[\\/]/.test(s) ||
    /^[A-Za-z]:$/.test(s) ||
    s.startsWith('\\\\') ||
    s.startsWith('/')
  );
}

function getEffectiveFilterQuery() {
  const raw = (state.drawerFilter || '').trim();
  if (!raw || isLikelyPathInput(raw)) return '';
  return raw.toLowerCase();
}

function formatShortParent(filePath) {
  if (!filePath) return '';
  const sep = filePath.includes('\\') ? '\\' : '/';
  const parts = filePath.split(/[/\\]+/).filter(Boolean);
  if (parts.length <= 1) return '';
  const parentParts = parts.slice(0, -1);
  if (parentParts.length <= 2) return parentParts.join(sep);
  return parentParts.slice(-2).join(sep);
}

function parseBreadcrumbs(dirPath) {
  if (!dirPath) return [];
  const isWin = /^[A-Za-z]:/.test(dirPath) || dirPath.startsWith('\\\\');
  if (isWin) {
    if (dirPath.startsWith('\\\\')) {
      const parts = dirPath.replace(/^\\\\+/, '').split(/\\+/).filter(Boolean);
      const out = [];
      if (parts.length >= 2) {
        let acc = `\\\\${parts[0]}\\${parts[1]}`;
        out.push({ label: acc, path: acc });
        for (let i = 2; i < parts.length; i++) {
          acc = `${acc}\\${parts[i]}`;
          out.push({ label: parts[i], path: acc });
        }
      }
      return out;
    }
    const clean = dirPath.replace(/\//g, '\\').replace(/\\+$/, '');
    const parts = clean.split('\\').filter(Boolean);
    const out = [];
    for (let i = 0; i < parts.length; i++) {
      if (i === 0) {
        out.push({ label: parts[0], path: `${parts[0]}\\` });
      } else {
        out.push({ label: parts[i], path: parts.slice(0, i + 1).join('\\') });
      }
    }
    return out;
  }
  const clean = dirPath.replace(/\/+$/, '');
  const parts = clean.split('/').filter(Boolean);
  const out = [{ label: '/', path: '/' }];
  for (let i = 0; i < parts.length; i++) {
    out.push({ label: parts[i], path: '/' + parts.slice(0, i + 1).join('/') });
  }
  return out;
}

function togglePlacesMenu(force) {
  const show = typeof force === 'boolean' ? force : els.placesMenu.classList.contains('hidden');
  if (show) renderPlacesMenu();
  els.placesMenu.classList.toggle('hidden', !show);
  els.btnPlacesMenu.classList.toggle('active', show);
  els.btnPlacesMenu.setAttribute('aria-expanded', String(show));
}

function closePlacesMenu() {
  els.placesMenu.classList.add('hidden');
  els.btnPlacesMenu.classList.remove('active');
  els.btnPlacesMenu.setAttribute('aria-expanded', 'false');
}

function isDirPinned(dirPath) {
  if (!dirPath) return false;
  const norm = dirPath.replace(/[\\/]+$/, '').toLowerCase();
  return state.pinnedDirs.some((d) => d.path.replace(/[\\/]+$/, '').toLowerCase() === norm);
}

function updatePinDirButton() {
  const pinned = isDirPinned(state.currentDir);
  els.btnPinDir.classList.toggle('pinned', pinned);
  els.btnPinDir.title = pinned ? t('unpinDirTitle') : t('pinDirTitle');
}

async function persistPinnedDirs() {
  if (!state.connected) return;
  try {
    const res = await callServer('app_save_pinned_dirs', { dirs: state.pinnedDirs });
    if (Array.isArray(res.pinnedDirs)) state.pinnedDirs = res.pinnedDirs;
  } catch {
    // ignore
  }
}

async function togglePinCurrentDir() {
  const dir = state.currentDir;
  if (!dir) return;
  const norm = dir.replace(/[\\/]+$/, '').toLowerCase();
  const existingIdx = state.pinnedDirs.findIndex(
    (d) => d.path.replace(/[\\/]+$/, '').toLowerCase() === norm
  );
  const parts = dir.replace(/[\\/]+$/, '').split(/[/\\]+/).filter(Boolean);
  const label = parts[parts.length - 1] || dir;
  if (existingIdx >= 0) {
    state.pinnedDirs.splice(existingIdx, 1);
    updatePinDirButton();
    renderPlacesMenu();
    await persistPinnedDirs();
    showToast(t('toastUnpinnedDir', label));
  } else {
    state.pinnedDirs.unshift({ path: dir, name: label });
    state.pinnedDirs = state.pinnedDirs.slice(0, 20);
    updatePinDirButton();
    renderPlacesMenu();
    await persistPinnedDirs();
    showToast(t('toastPinnedDir', label));
  }
}

async function unpinDir(dirPath) {
  const norm = dirPath.replace(/[\\/]+$/, '').toLowerCase();
  state.pinnedDirs = state.pinnedDirs.filter(
    (d) => d.path.replace(/[\\/]+$/, '').toLowerCase() !== norm
  );
  updatePinDirButton();
  renderPlacesMenu();
  await persistPinnedDirs();
}

function renderPlacesMenu() {
  els.placesMenu.innerHTML = '';
  const curNorm = (state.currentDir || '').replace(/[\\/]+$/, '').toLowerCase();

  // 1. Starred / Pinned Folders
  if (state.pinnedDirs.length > 0) {
    const lbl = document.createElement('div');
    lbl.className = 'places-section-label';
    lbl.textContent = t('placesSectionPinned');
    els.placesMenu.appendChild(lbl);

    for (const p of state.pinnedDirs) {
      const btn = document.createElement('div');
      btn.className = 'places-item';
      btn.setAttribute('role', 'menuitem');
      if (p.path.replace(/[\\/]+$/, '').toLowerCase() === curNorm) btn.classList.add('active');
      btn.title = p.path;

      const ico = document.createElement('span');
      ico.className = 'places-item-ico star';
      ico.innerHTML = SVG_STAR_SM;

      const body = document.createElement('span');
      body.className = 'places-item-body';
      const nameEl = document.createElement('span');
      nameEl.className = 'places-item-name';
      nameEl.textContent = p.name;
      const pathEl = document.createElement('span');
      pathEl.className = 'places-item-path';
      pathEl.textContent = p.path;
      body.appendChild(nameEl);
      body.appendChild(pathEl);

      const unpin = document.createElement('button');
      unpin.className = 'places-unpin-btn';
      unpin.type = 'button';
      unpin.textContent = '×';
      unpin.title = t('unpinItemTitle');
      unpin.onclick = (e) => {
        e.stopPropagation();
        unpinDir(p.path);
      };

      btn.appendChild(ico);
      btn.appendChild(body);
      btn.appendChild(unpin);
      btn.onclick = () => {
        closePlacesMenu();
        loadDirectory(p.path);
      };
      els.placesMenu.appendChild(btn);
    }

    const sep = document.createElement('div');
    sep.className = 'places-sep';
    els.placesMenu.appendChild(sep);
  }

  // 2. Quick Places (non-drives)
  const quickPlaces = state.quickDirs.filter((d) => !d.isDrive);
  const drives = state.quickDirs.filter((d) => d.isDrive);

  if (quickPlaces.length > 0) {
    const lbl = document.createElement('div');
    lbl.className = 'places-section-label';
    lbl.textContent = t('placesSectionQuick');
    els.placesMenu.appendChild(lbl);

    for (const d of quickPlaces) {
      const btn = document.createElement('button');
      btn.className = 'places-item';
      btn.type = 'button';
      btn.setAttribute('role', 'menuitem');
      if (d.path.replace(/[\\/]+$/, '').toLowerCase() === curNorm) btn.classList.add('active');
      btn.title = d.path;
      const localizedLabel =
        d.key && t(`quickDirs.${d.key}`) !== `quickDirs.${d.key}` ? t(`quickDirs.${d.key}`) : d.label;

      btn.innerHTML = `<span class="places-item-ico">${SVG_FOLDER_CLOSED}</span><span class="places-item-body"><span class="places-item-name"></span><span class="places-item-path"></span></span>`;
      btn.querySelector('.places-item-name').textContent = localizedLabel;
      btn.querySelector('.places-item-path').textContent = d.path;
      btn.onclick = () => {
        closePlacesMenu();
        loadDirectory(d.path);
      };
      els.placesMenu.appendChild(btn);
    }
  }

  // 3. Drives (compact single pill strip at bottom)
  if (drives.length > 0) {
    const sep = document.createElement('div');
    sep.className = 'places-sep';
    els.placesMenu.appendChild(sep);

    const lbl = document.createElement('div');
    lbl.className = 'places-section-label';
    lbl.textContent = t('placesSectionDrives');
    els.placesMenu.appendChild(lbl);

    const row = document.createElement('div');
    row.className = 'places-drives-row';
    for (const d of drives) {
      const pill = document.createElement('button');
      pill.className = 'drive-pill';
      pill.type = 'button';
      if (curNorm.startsWith(d.path.replace(/[\\/]+$/, '').toLowerCase())) pill.classList.add('active');
      pill.textContent = d.label;
      pill.title = d.path;
      pill.onclick = () => {
        closePlacesMenu();
        loadDirectory(d.path);
      };
      row.appendChild(pill);
    }
    els.placesMenu.appendChild(row);
  }

  // 4. Subtle toggle for showing hidden/empty folders & .txt files
  const sepBottom = document.createElement('div');
  sepBottom.className = 'places-sep';
  els.placesMenu.appendChild(sepBottom);

  const toggleBtn = document.createElement('button');
  toggleBtn.className = 'places-toggle-item';
  toggleBtn.type = 'button';
  toggleBtn.innerHTML = `<span></span><span class="places-toggle-tag"></span>`;
  toggleBtn.querySelector('span').textContent = t('placesShowAll');
  const tag = toggleBtn.querySelector('.places-toggle-tag');
  tag.textContent = state.treeShowAll ? t('placesShowAllOn') : t('placesShowAllOff');
  tag.classList.toggle('on', state.treeShowAll);
  toggleBtn.onclick = async (e) => {
    e.stopPropagation();
    const expandedPaths = Array.from(state.expandedDirs).map(
      (k) => state.dirCache.get(k)?.directory || k
    );
    state.treeShowAll = !state.treeShowAll;
    state.dirCache.clear();
    renderPlacesMenu();
    await loadDirectory(state.currentDir, { preserveExpanded: true });
    // Refresh any currently expanded folders under the new visibility setting
    for (const p of expandedPaths) {
      try {
        const sub = await callServer('app_list_dir', { dirPath: p, showAll: state.treeShowAll });
        state.dirCache.set(sub.directory.toLowerCase(), sub);
      } catch {
        state.expandedDirs.delete(p.toLowerCase());
      }
    }
    renderFileTree();
  };
  els.placesMenu.appendChild(toggleBtn);
}

function renderBreadcrumbs(dirPath) {
  els.treeBreadcrumbs.innerHTML = '';
  const crumbs = parseBreadcrumbs(dirPath);
  crumbs.forEach((c, idx) => {
    if (idx > 0) {
      const sep = document.createElement('span');
      sep.className = 'crumb-sep';
      sep.textContent = '›';
      els.treeBreadcrumbs.appendChild(sep);
    }
    const btn = document.createElement('button');
    btn.className = idx === crumbs.length - 1 ? 'crumb-btn current' : 'crumb-btn';
    btn.type = 'button';
    btn.textContent = c.label;
    btn.title = c.path;
    btn.onclick = () => {
      if (idx < crumbs.length - 1) loadDirectory(c.path);
    };
    els.treeBreadcrumbs.appendChild(btn);
  });
  // Always keep deepest (current) folder name scrolled into view on the right
  requestAnimationFrame(() => {
    els.treeBreadcrumbs.scrollLeft = els.treeBreadcrumbs.scrollWidth;
  });
}

function appendIndentGuides(rowEl, depth) {
  const visDepth = Math.min(depth, 7);
  rowEl.style.paddingLeft = `${6 + visDepth * 14}px`;
  if (visDepth <= 0) return;
  const guides = document.createElement('span');
  guides.className = 'tree-guides';
  for (let i = 0; i < visDepth; i++) {
    const g = document.createElement('span');
    g.className = 'tree-guide';
    guides.appendChild(g);
  }
  rowEl.appendChild(guides);
}

function subtreeMatchesFilter(dirPath, filter) {
  const cached = state.dirCache.get(dirPath.toLowerCase());
  if (!cached) return false;
  for (const f of cached.files || []) {
    if (f.name.toLowerCase().includes(filter)) return true;
  }
  for (const sub of cached.folders || []) {
    if (sub.name.toLowerCase().includes(filter)) return true;
    if (subtreeMatchesFilter(sub.path, filter)) return true;
  }
  return false;
}

function collectVisibleTreeMatches(dirPath, filter, out) {
  const cached = state.dirCache.get(dirPath.toLowerCase());
  if (!cached) return;
  for (const f of cached.files || []) {
    if (!filter || f.name.toLowerCase().includes(filter)) out.push(f.path);
  }
  for (const sub of cached.folders || []) {
    const key = sub.path.toLowerCase();
    if (state.expandedDirs.has(key) || (filter && subtreeMatchesFilter(sub.path, filter))) {
      collectVisibleTreeMatches(sub.path, filter, out);
    }
  }
}

function renderTreeBranch(dirPath, depth, filter, container, activePath) {
  const listing = state.dirCache.get(dirPath.toLowerCase());
  if (!listing) return 0;

  let rendered = 0;

  for (const folder of listing.folders || []) {
    const key = folder.path.toLowerCase();
    const selfMatches = !filter || folder.name.toLowerCase().includes(filter);
    const childMatches = Boolean(filter) && subtreeMatchesFilter(folder.path, filter);
    if (filter && !selfMatches && !childMatches) continue;

    const isExpanded = state.expandedDirs.has(key) || childMatches;
    const isLoading = state.loadingDirs.has(key);

    const row = document.createElement('div');
    row.className = 'tree-row folder-row';
    row.title = folder.path;
    appendIndentGuides(row, depth);

    const chev = document.createElement('span');
    chev.className = isExpanded ? 'tree-chevron expanded' : 'tree-chevron';
    chev.innerHTML = SVG_CHEVRON;

    const ico = document.createElement('span');
    ico.className = 'tree-folder-ico';
    ico.innerHTML = isExpanded ? SVG_FOLDER_OPEN : SVG_FOLDER_CLOSED;

    const nameSpan = document.createElement('span');
    nameSpan.className = 'tree-row-name';
    nameSpan.textContent = folder.name;

    row.appendChild(chev);
    row.appendChild(ico);
    row.appendChild(nameSpan);

    if (isLoading) {
      const sub = document.createElement('span');
      sub.className = 'tree-row-sub';
      sub.textContent = '…';
      row.appendChild(sub);
    } else {
      const focusBtn = document.createElement('button');
      focusBtn.className = 'tree-focus-btn';
      focusBtn.type = 'button';
      focusBtn.textContent = '→';
      focusBtn.title = t('focusFolderTitle');
      focusBtn.onclick = (e) => {
        e.stopPropagation();
        loadDirectory(folder.path);
      };
      row.appendChild(focusBtn);
    }

    row.onclick = () => toggleTreeFolder(folder.path);
    row.ondblclick = (e) => {
      e.stopPropagation();
      loadDirectory(folder.path);
    };

    container.appendChild(row);
    rendered++;

    if (isExpanded && !isLoading) {
      const subListing = state.dirCache.get(key);
      if (subListing) {
        const subCount = renderTreeBranch(
          folder.path,
          depth + 1,
          selfMatches && filter ? '' : filter,
          container,
          activePath
        );
        if (subCount === 0 && !filter) {
          const empty = document.createElement('div');
          empty.className = 'tree-empty-sub';
          empty.style.paddingLeft = `${24 + Math.min(depth + 1, 7) * 14}px`;
          empty.textContent = t('emptySubfolder');
          container.appendChild(empty);
        }
      }
    }
  }

  for (const file of listing.files || []) {
    if (filter && !file.name.toLowerCase().includes(filter)) continue;
    const row = document.createElement('button');
    row.className = 'tree-row file-row';
    row.type = 'button';
    row.dataset.filePath = file.path;
    if (activePath && file.path.toLowerCase() === activePath) row.classList.add('active');
    row.title = file.path;
    appendIndentGuides(row, depth);

    // Subtle spacer aligning file badge neatly beneath folder icons
    const spacer = document.createElement('span');
    spacer.style.width = '10px';
    spacer.style.flexShrink = '0';

    const badge = document.createElement('span');
    badge.className = `mini-badge ${file.category}`;
    badge.textContent = badgeLetter(file.category);

    const nameSpan = document.createElement('span');
    nameSpan.className = 'tree-row-name';
    nameSpan.textContent = file.name;

    const sub = document.createElement('span');
    sub.className = 'tree-row-sub';
    sub.textContent = formatSize(file.size);

    row.appendChild(spacer);
    row.appendChild(badge);
    row.appendChild(nameSpan);
    row.appendChild(sub);
    row.onclick = () => openServerFile(file.path);

    container.appendChild(row);
    rendered++;
  }

  return rendered;
}

function renderFileTree() {
  els.dirList.innerHTML = '';
  if (!state.currentDir) return;
  const listing = state.dirCache.get(state.currentDir.toLowerCase());
  if (!listing) return;

  const filter = getEffectiveFilterQuery();
  const activePath = state.currentFile?.filePath?.toLowerCase();
  const count = renderTreeBranch(state.currentDir, 0, filter, els.dirList, activePath);

  if (count === 0) {
    const div = document.createElement('div');
    div.className = 'empty-list-msg';
    div.textContent = filter ? t('noFilterMatches') : t('emptyDir');
    els.dirList.appendChild(div);
  }
}

async function toggleTreeFolder(folderPath) {
  const key = folderPath.toLowerCase();
  if (state.expandedDirs.has(key)) {
    state.expandedDirs.delete(key);
    renderFileTree();
    return;
  }
  state.expandedDirs.add(key);
  if (state.dirCache.has(key)) {
    renderFileTree();
    return;
  }
  state.loadingDirs.add(key);
  renderFileTree();
  try {
    const listing = await callServer('app_list_dir', { dirPath: folderPath, showAll: state.treeShowAll });
    state.dirCache.set(listing.directory.toLowerCase(), listing);
    state.dirCache.set(key, listing);
  } catch (err) {
    state.expandedDirs.delete(key);
    showToast(err.message);
  } finally {
    state.loadingDirs.delete(key);
    renderFileTree();
  }
}

function renderDirectory(listing, { preserveExpanded = false } = {}) {
  if (!listing) return;
  const prevRoot = (state.currentDir || '').toLowerCase();
  const nextRoot = listing.directory.toLowerCase();
  state.currentDir = listing.directory;
  state.parentDir = listing.parent;
  state.dirCache.set(nextRoot, listing);
  if (!preserveExpanded && prevRoot && prevRoot !== nextRoot) {
    state.expandedDirs.clear();
  }
  renderBreadcrumbs(listing.directory);
  updatePinDirButton();
  renderFileTree();
}

async function ensureActiveFileRevealedInTree() {
  const fp = state.currentFile?.filePath;
  if (!fp) return;
  const sep = fp.includes('\\') ? '\\' : '/';
  const lastSep = Math.max(fp.lastIndexOf('\\'), fp.lastIndexOf('/'));
  if (lastSep <= 0) return;
  const parentDir = fp.slice(0, lastSep) + (lastSep === 2 && fp[1] === ':' ? '\\' : '');
  const rootNorm = (state.currentDir || '').replace(/[\\/]+$/, '').toLowerCase();
  const parentNorm = parentDir.replace(/[\\/]+$/, '').toLowerCase();

  if (!rootNorm || (!parentNorm.startsWith(rootNorm + sep.toLowerCase()) && parentNorm !== rootNorm)) {
    await loadDirectory(parentDir);
  } else if (parentNorm !== rootNorm) {
    // Expand intermediate subfolders from root down to parentDir (up to 4 levels)
    const rel = parentDir.slice(state.currentDir.replace(/[\\/]+$/, '').length).replace(/^[\\/]+/, '');
    const segs = rel.split(/[/\\]+/).filter(Boolean);
    if (segs.length <= 4) {
      let acc = state.currentDir.replace(/[\\/]+$/, '');
      for (const seg of segs) {
        acc = `${acc}${sep}${seg}`;
        const key = acc.toLowerCase();
        state.expandedDirs.add(key);
        if (!state.dirCache.has(key)) {
          try {
            const sub = await callServer('app_list_dir', { dirPath: acc, showAll: state.treeShowAll });
            state.dirCache.set(key, sub);
          } catch {
            break;
          }
        }
      }
      renderFileTree();
    } else {
      await loadDirectory(parentDir);
    }
  }
  requestAnimationFrame(() => {
    const activeRow = els.dirList.querySelector('.tree-row.active');
    activeRow?.scrollIntoView({ block: 'nearest' });
  });
}

function renderConversationDocs() {
  const docs = state.conversationDocs || [];

  els.convDocCount.textContent = String(docs.length);
  els.convDocCount.classList.toggle('hidden', docs.length === 0);

  if (els.convTitleLabel) {
    const title = state.conversation?.title?.trim();
    els.convTitleLabel.textContent = title ? `${t('convHeaderLabel')} · ${title}` : t('convHeaderLabel');
    els.convTitleLabel.title = title || t('convHeaderLabel');
  }

  els.convDocList.innerHTML = '';
  const filter = getEffectiveFilterQuery();
  const filtered = filter
    ? docs.filter(
        (d) =>
          d.fileName.toLowerCase().includes(filter) ||
          (d.filePath || '').toLowerCase().includes(filter)
      )
    : docs;

  if (!filtered.length) {
    const div = document.createElement('div');
    div.className = 'empty-list-msg';
    div.textContent = filter && docs.length ? t('noFilterMatches') : t('noConvDocs');
    els.convDocList.appendChild(div);
    return;
  }

  const activePath = state.currentFile?.filePath?.toLowerCase();
  for (const item of filtered) {
    const btn = document.createElement('button');
    btn.className = 'doc-card-row';
    btn.type = 'button';
    btn.dataset.filePath = item.filePath;
    if (activePath && item.filePath.toLowerCase() === activePath) btn.classList.add('active');
    btn.title = `${item.filePath}\n${formatSize(item.size)}`;
    const timeText = formatRelTime(item.lastSeenAt || item.modifiedAt) || formatSize(item.size);
    const parentHint = formatShortParent(item.filePath);

    btn.innerHTML = `<span class="mini-badge ${item.category}">${badgeLetter(item.category)}</span><span class="doc-card-body"><span class="doc-card-name"></span><span class="doc-card-meta"></span></span><span class="doc-card-right"><span class="doc-card-time">${timeText}</span></span>`;
    btn.querySelector('.doc-card-name').textContent = item.fileName;
    btn.querySelector('.doc-card-meta').textContent = parentHint || formatSize(item.size);
    btn.onclick = () => openServerFile(item.filePath);
    els.convDocList.appendChild(btn);
  }
}

function renderRecent() {
  const all = state.recent || [];
  els.recentCount.textContent = String(all.length);
  els.recentCount.classList.toggle('hidden', all.length === 0);
  els.btnClearRecent.classList.toggle('hidden', all.length === 0);

  els.recentList.innerHTML = '';
  const filter = getEffectiveFilterQuery();
  const filtered = filter
    ? all.filter(
        (item) =>
          item.fileName.toLowerCase().includes(filter) ||
          (item.filePath || '').toLowerCase().includes(filter)
      )
    : all;

  if (!filtered.length) {
    const div = document.createElement('div');
    div.className = 'empty-list-msg';
    div.textContent = filter && all.length ? t('noFilterMatches') : t('noRecentDocs');
    els.recentList.appendChild(div);
    return;
  }

  const activePath = state.currentFile?.filePath?.toLowerCase();
  for (const item of filtered) {
    const row = document.createElement('div');
    row.className = 'doc-card-row';
    row.dataset.filePath = item.filePath;
    if (activePath && item.filePath.toLowerCase() === activePath) row.classList.add('active');
    row.title = item.filePath;
    const parentHint = formatShortParent(item.filePath);

    row.innerHTML = `<span class="mini-badge ${item.category}">${badgeLetter(item.category)}</span><span class="doc-card-body"><span class="doc-card-name"></span><span class="doc-card-meta"></span></span><span class="doc-card-right"><span class="doc-card-time">${formatSize(item.size)}</span></span>`;
    row.querySelector('.doc-card-name').textContent = item.fileName;
    row.querySelector('.doc-card-meta').textContent = parentHint || formatRelTime(item.openedAt);

    const rmBtn = document.createElement('button');
    rmBtn.className = 'doc-card-remove';
    rmBtn.type = 'button';
    rmBtn.textContent = '×';
    rmBtn.title = t('removeRecentTitle');
    rmBtn.onclick = async (e) => {
      e.stopPropagation();
      try {
        const res = await callServer('app_remove_recent', { filePath: item.filePath });
        state.recent = res.recent || [];
        renderRecent();
      } catch {
        // ignore
      }
    };
    row.querySelector('.doc-card-right').appendChild(rmBtn);
    row.onclick = () => openServerFile(item.filePath);
    els.recentList.appendChild(row);
  }
}

function refreshActiveDrawerHighlight() {
  const activePath = state.currentFile?.filePath?.toLowerCase() || '';
  for (const el of els.drawer.querySelectorAll('.tree-row.file-row, .doc-card-row')) {
    const fp = (el.dataset.filePath || '').toLowerCase();
    el.classList.toggle('active', Boolean(activePath) && fp === activePath);
  }
}

// ---------- Server RPC ----------
async function callServer(name, args = {}) {
  const res = await app.callServerTool({ name, arguments: args });
  if (res?.isError) {
    const text = res.content?.find((c) => c.type === 'text')?.text || 'Operation failed';
    throw new Error(text);
  }
  return res?.structuredContent || {};
}

function applyEditionPayload(edition) {
  if (!edition) return;
  updateEditionState(edition);
  syncProBadgeVisibility();
  getProHook('onEditionChanged')?.(getEdition());
}

function applyConversationPayload(data, { bind = false } = {}) {
  if (!data) return;
  if (data.edition) applyEditionPayload(data.edition);
  if (data.conversation !== undefined) {
    state.conversation = data.conversation;
    if (bind || !state.boundConversationId) {
      state.boundConversationId = data.conversation?.id || state.boundConversationId;
    }
  }
  if (Array.isArray(data.conversations)) state.conversations = data.conversations;
  if (Array.isArray(data.conversationDocs)) state.conversationDocs = data.conversationDocs;
  if (typeof data.transcriptMtimeMs === 'number') state.transcriptMtimeMs = data.transcriptMtimeMs;
  if (Array.isArray(data.quickDirs)) {
    state.quickDirs = data.quickDirs;
    renderPlacesMenu();
  }
  if (Array.isArray(data.pinnedDirs)) {
    state.pinnedDirs = data.pinnedDirs;
    renderPlacesMenu();
    updatePinDirButton();
  }
  if (Array.isArray(data.recent)) {
    state.recent = data.recent;
    renderRecent();
  }
  if (Array.isArray(data.openTabs)) {
    mergeHydratedTabs(data.openTabs);
  }
  renderConversationDocs();
}

async function loadHome() {
  try {
    const data = await callServer('app_get_home', {});
    applyConversationPayload(data);
    if (!state.currentDir && data.defaultDirectory) await loadDirectory(data.defaultDirectory);
  } catch {
    // ignore outside host
  }
}

async function loadConversation(conversationId) {
  try {
    const data = await callServer('app_get_conversation', conversationId ? { conversationId } : {});
    applyConversationPayload(data, { bind: true });
    if (data.listing) renderDirectory(data.listing);
    else if (data.directory) await loadDirectory(data.directory);
  } catch (err) {
    showToast(err.message);
  }
}

async function loadDirectory(dirPath, opts = {}) {
  try {
    const listing = await callServer('app_list_dir', {
      ...(dirPath ? { dirPath } : {}),
      showAll: state.treeShowAll,
    });
    renderDirectory(listing, opts);
  } catch (err) {
    showToast(err.message);
  }
}

// ---------- Persistent Cross-Directory Open Tabs ----------
let saveTabsTimer = null;

function captureCurrentViewPosition() {
  const fp = state.currentFile?.filePath;
  if (!fp) return;
  const key = fp.toLowerCase();
  const cat = state.currentFile.category;
  const pos = {};
  if (cat === 'pdf') {
    pos.pdfPage = pdfViewer.currentPage || 1;
    pos.scrollTop = els.pdfPagesHost.scrollTop || 0;
  } else if (cat === 'markdown') {
    pos.scrollTop = els.mdView.scrollTop || 0;
  } else if (cat === 'word') {
    pos.scrollTop = state.wordMode === 'layout' ? els.wordLayoutHost.scrollTop : els.wordView.scrollTop;
  } else if (cat === 'excel') {
    pos.scrollTop = els.excelGridWrap.scrollTop || 0;
  } else if (cat === 'ppt') {
    pos.scrollTop = els.pptStageHost.scrollTop || 0;
  }
  state.viewPositions.set(key, pos);
  const tab = state.openTabs.find((x) => x.filePath.toLowerCase() === key);
  if (tab) {
    if (pos.pdfPage) tab.pdfPage = pos.pdfPage;
    if (typeof pos.scrollTop === 'number') tab.scrollTop = Math.round(pos.scrollTop);
  }
}

function restoreViewPositionFor(file) {
  if (!file?.filePath) return;
  const key = file.filePath.toLowerCase();
  const saved = state.viewPositions.get(key) || state.openTabs.find((x) => x.filePath.toLowerCase() === key);
  if (!saved) return;
  if (file.category === 'pdf' && saved.pdfPage > 1) {
    pdfViewer.goToPage(saved.pdfPage, { instant: true });
  } else if (saved.scrollTop > 0) {
    requestAnimationFrame(() => {
      if (file.category === 'markdown') els.mdView.scrollTop = saved.scrollTop;
      else if (file.category === 'word') {
        if (state.wordMode === 'layout') els.wordLayoutHost.scrollTop = saved.scrollTop;
        else els.wordView.scrollTop = saved.scrollTop;
      } else if (file.category === 'excel') els.excelGridWrap.scrollTop = saved.scrollTop;
      else if (file.category === 'ppt') els.pptStageHost.scrollTop = saved.scrollTop;
    });
  }
}

function persistOpenTabsDebounced() {
  if (!state.connected) return;
  clearTimeout(saveTabsTimer);
  saveTabsTimer = setTimeout(() => {
    callServer('app_save_open_tabs', { tabs: state.openTabs.slice(0, 20) }).catch(() => {});
  }, 220);
}

function ensureOpenTab(meta, { persist = true } = {}) {
  if (!meta?.filePath) return;
  const norm = meta.filePath.toLowerCase();
  // Remove from closed stack if reopened
  state.closedTabStack = state.closedTabStack.filter((x) => x.filePath.toLowerCase() !== norm);

  const existing = state.openTabs.find((x) => x.filePath.toLowerCase() === norm);
  if (existing) {
    existing.fileName = meta.fileName || existing.fileName;
    existing.size = meta.size ?? existing.size;
    existing.mtimeMs = meta.mtimeMs ?? existing.mtimeMs;
    if (meta.pdfPage && !existing.pdfPage) existing.pdfPage = meta.pdfPage;
    if (meta.scrollTop && !existing.scrollTop) existing.scrollTop = meta.scrollTop;
  } else {
    state.openTabs.push({
      filePath: meta.filePath,
      fileName: meta.fileName || meta.name || meta.filePath.split(/[/\\]/).pop(),
      ext: meta.ext || '',
      category: meta.category || getCategoryFromName(meta.fileName || meta.filePath) || 'markdown',
      size: meta.size || 0,
      mtimeMs: meta.mtimeMs || 0,
      pdfPage: meta.pdfPage,
      scrollTop: meta.scrollTop,
    });
    if (state.openTabs.length > 20) state.openTabs.shift();
  }
  if (meta.pdfPage || meta.scrollTop) {
    if (!state.viewPositions.has(norm)) {
      state.viewPositions.set(norm, { pdfPage: meta.pdfPage, scrollTop: meta.scrollTop });
    }
  }
  if (persist) persistOpenTabsDebounced();
}

function mergeHydratedTabs(tabs) {
  if (!Array.isArray(tabs) || !tabs.length) return;
  for (const item of tabs) ensureOpenTab(item, { persist: false });
  renderSiblings();
}

function clearCurrentPreview() {
  closeFindBar();
  getProHook('onFileChanged')?.(null);
  pdfViewer.destroy();
  cleanupPpt();
  hideAllViews();
  hideSelectionPopover();
  clearQuotesSilent();
  state.currentFile = null;
  state.workbook = null;
  updateHeaderForFile(null);
  els.emptyState.classList.remove('hidden');
  refreshActiveDrawerHighlight();
  renderSiblings();
}

async function closeSiblingTab(filePath) {
  const norm = filePath.toLowerCase();
  const idx = state.openTabs.findIndex((item) => item.filePath.toLowerCase() === norm);
  if (idx >= 0) {
    const [removed] = state.openTabs.splice(idx, 1);
    state.closedTabStack = [
      removed,
      ...state.closedTabStack.filter((x) => x.filePath.toLowerCase() !== norm),
    ].slice(0, 12);
    persistOpenTabsDebounced();
  }

  const isActive = state.currentFile?.filePath?.toLowerCase() === norm;
  if (isActive) {
    if (state.openTabs.length > 0) {
      const nextTab = state.openTabs[Math.min(idx, state.openTabs.length - 1)];
      await openServerFile(nextTab.filePath);
    } else {
      clearCurrentPreview();
    }
  } else {
    renderSiblings();
  }
}

async function restoreLastClosedTab() {
  const item = state.closedTabStack.shift();
  if (!item?.filePath) return;
  ensureOpenTab(item);
  await openServerFile(item.filePath);
}

function renderSiblings() {
  const visible = state.openTabs || [];
  const closedCount = state.closedTabStack.length;
  // Show tab bar whenever 2+ open tabs exist, or 1+ closed tab can be restored
  if (visible.length <= 1 && closedCount === 0) {
    els.siblingBar.classList.add('hidden');
    return;
  }

  els.siblingBar.classList.remove('hidden');
  els.siblingTabs.innerHTML = '';
  const activePath = state.currentFile?.filePath?.toLowerCase();

  for (const item of visible) {
    const chip = document.createElement('div');
    chip.className = 'sibling-chip';
    if (activePath && item.filePath.toLowerCase() === activePath) chip.classList.add('active');
    chip.title = item.filePath;

    const mainBtn = document.createElement('button');
    mainBtn.className = 'sibling-chip-main';
    mainBtn.type = 'button';
    mainBtn.innerHTML = `<span class="mini-badge ${item.category}" style="height:15px;font-size:8.5px;">${badgeLetter(item.category)}</span><span class="sibling-chip-name"></span>`;
    mainBtn.querySelector('.sibling-chip-name').textContent = item.fileName;
    mainBtn.onclick = () => openServerFile(item.filePath);

    const closeBtn = document.createElement('button');
    closeBtn.className = 'chip-close';
    closeBtn.type = 'button';
    closeBtn.textContent = '×';
    closeBtn.onclick = (e) => {
      e.stopPropagation();
      closeSiblingTab(item.filePath);
    };

    chip.appendChild(mainBtn);
    chip.appendChild(closeBtn);
    els.siblingTabs.appendChild(chip);
  }

  els.btnRestoreTabs.classList.toggle('hidden', closedCount === 0);
  if (closedCount > 0) els.btnRestoreTabs.title = `${t('restoreTabsTitle')} (${closedCount})`;
}

// ---------- File Openers ----------
async function openSamplePaper() {
  captureCurrentViewPosition();
  state.isBusy = true;
  setLoading(true, t('renderingPdf'));
  try {
    const data = await callServer('app_get_sample_pdf', {});
    state.currentFile = {
      filePath: data.filePath || '',
      fileName: data.fileName || 'CitePane-QuickStart.pdf',
      ext: '.pdf',
      renderExt: '.pdf',
      category: 'pdf',
      size: data.size || 0,
      mtimeMs: data.mtimeMs || 0,
      buffer: base64ToArrayBuffer(data.base64),
      isSample: true,
    };
    if (state.currentFile.filePath) ensureOpenTab(state.currentFile);
    setDrawerOpen(false);
    renderSiblings();
    await renderCurrentFile();
    showToast(t('toastSampleLoaded'));
  } catch (err) {
    showError(err.message);
  } finally {
    state.isBusy = false;
  }
}

async function openServerFile(filePath, { silent = false } = {}) {
  if (!filePath) return;
  captureCurrentViewPosition();
  state.isBusy = true;
  if (!silent) setLoading(true, t('loadingDoc'));

  try {
    const data = await callServer('app_load_file', { filePath });
    if (data.recent) {
      state.recent = data.recent;
      renderRecent();
    }
    if (data.siblings?.length) {
      state.latestDirMtimeMs = Math.max(state.latestDirMtimeMs, data.siblings[0]?.mtimeMs || 0);
    }
    if (data.directory && !state.currentDir) state.currentDir = data.directory;

    const prevPath = state.currentFile?.filePath || '';
    const prevMtime = state.currentFile?.mtimeMs || 0;
    const fileChangedOrModified =
      Boolean(prevPath) && (data.filePath !== prevPath || (data.mtimeMs && data.mtimeMs !== prevMtime));

    const buffer = data.base64 ? base64ToArrayBuffer(data.base64) : null;
    state.currentFile = {
      filePath: data.filePath,
      fileName: data.fileName,
      ext: data.ext,
      renderExt: data.renderExt,
      category: data.category,
      size: data.size,
      mtimeMs: data.mtimeMs || 0,
      convertedFromLegacy: data.convertedFromLegacy,
      buffer,
      csvText: data.csvText,
      textContent: data.textContent,
    };

    // Keep all previously opened cross-directory files in Open Tabs!
    ensureOpenTab(state.currentFile);

    if (fileChangedOrModified && !hasProFeature('multiQuoteBasket')) clearQuotesSilent();
    if (window.innerWidth < 860) setDrawerOpen(false);
    renderSiblings();
    await renderCurrentFile();
    restoreViewPositionFor(state.currentFile);
    refreshActiveDrawerHighlight();
  } catch (err) {
    if (!silent) showError(err.message);
  } finally {
    state.isBusy = false;
  }
}

async function openLocalPickedFile(file) {
  const category = getCategoryFromName(file.name);
  if (!category) {
    showToast(t('unsupportedPickHint'));
    return;
  }
  const ext = '.' + file.name.split('.').pop().toLowerCase();
  if (ext === '.doc' || ext === '.ppt') {
    showToast(t('legacyPickHint'));
    return;
  }
  setLoading(true, t('loadingDoc'));
  if (!hasProFeature('multiQuoteBasket')) clearQuotesSilent();

  try {
    let buffer = null;
    let csvText = null;
    let textContent = null;
    if (category === 'markdown') {
      textContent = await file.text();
    } else if (ext === '.csv' || ext === '.tsv') {
      const ab = await file.arrayBuffer();
      try {
        csvText = new TextDecoder('utf-8', { fatal: true }).decode(ab);
      } catch {
        csvText = new TextDecoder('gb18030').decode(ab);
      }
    } else {
      buffer = await file.arrayBuffer();
    }

    state.currentFile = {
      filePath: '',
      fileName: file.name,
      ext,
      renderExt: ext,
      category,
      size: file.size,
      buffer,
      csvText,
      textContent,
      isLocalPick: true,
    };
    if (window.innerWidth < 760) setDrawerOpen(false);
    await renderCurrentFile();
  } catch (err) {
    showError(err.message);
  }
}

async function openFromFileEntrypoint(fileEntry, verifiedLocalPath = '') {
  if (!fileEntry?.resourceUri) return;
  const uri = fileEntry.resourceUri;
  if (state.lastFileEntrypointUri === uri && state.currentFile) {
    if (verifiedLocalPath && !state.currentFile.filePath) {
      state.currentFile.filePath = verifiedLocalPath;
      updateHeaderForFile(state.currentFile);
      renderSiblings();
    }
    return;
  }
  if (!hasProFeature('multiQuoteBasket')) clearQuotesSilent();
  state.lastFileEntrypointUri = uri;

  if (verifiedLocalPath) {
    await openServerFile(verifiedLocalPath);
    return;
  }

  const fileName = fileEntry.name || 'document';
  const category = getCategoryFromName(fileName);
  const ext = fileName.includes('.') ? '.' + fileName.split('.').pop().toLowerCase() : '';
  if (!category) {
    showError(`Unsupported file: ${fileName}`);
    return;
  }
  if (ext === '.doc' || ext === '.ppt') {
    setLoading(true, t('loadingDoc'));
    state.lastFileEntrypointUri = '';
    return;
  }

  setLoading(true, t('loadingDoc'));
  try {
    const res = await app.readServerResource({ uri });
    const item = res?.contents?.[0];
    let buffer = null;
    let csvText = null;
    let textContent = null;
    let size = 0;

    if (item?.blob) {
      buffer = base64ToArrayBuffer(item.blob);
      size = buffer.byteLength;
      if (category === 'markdown') textContent = new TextDecoder('utf-8').decode(buffer);
      else if (ext === '.csv' || ext === '.tsv') csvText = new TextDecoder('utf-8').decode(buffer);
    } else if (typeof item?.text === 'string') {
      textContent = item.text;
      csvText = item.text;
      buffer = new TextEncoder().encode(item.text).buffer;
      size = buffer.byteLength;
    } else {
      throw new Error('Empty resource payload');
    }

    state.currentFile = {
      filePath: '',
      fileName,
      ext,
      renderExt: ext,
      category,
      size,
      buffer,
      csvText,
      textContent,
    };
    setDrawerOpen(false);
    await renderCurrentFile();
  } catch (err) {
    try {
      const loc = await callServer('app_locate_file', { fileName });
      if (loc?.filePath) {
        await openServerFile(loc.filePath);
        return;
      }
    } catch {
      // ignore
    }
    state.lastFileEntrypointUri = '';
    showError(err.message);
  }
}

// ---------- True Cross-Page PDF & DOM Find (Zero Double-Text Ghosting!) ----------
function closeFindBar() {
  clearFindHighlights();
  els.findBar.classList.add('hidden');
  els.btnWordFind?.classList.remove('active');
  els.btnMdFind?.classList.remove('active');
  els.btnPdfFind?.classList.remove('active');
}

function clearFindHighlights() {
  pdfViewer.clearSearchHighlights();
  for (const mark of document.querySelectorAll('mark.ov-find-hit')) {
    const parent = mark.parentNode;
    if (!parent) continue;
    parent.replaceChild(document.createTextNode(mark.textContent || ''), mark);
    parent.normalize();
  }
  state.findMatches = [];
  state.pdfFindMatches = [];
  state.findIndex = -1;
  if (els.findCount) els.findCount.textContent = '0 / 0';
}

let pdfFindDebounce = null;
function runFind(query) {
  const cat = state.currentFile?.category;
  if (cat === 'pdf') {
    clearTimeout(pdfFindDebounce);
    const q = (query || '').trim();
    if (!q) {
      clearFindHighlights();
      return;
    }
    els.findCount.textContent = t('findSearching');
    pdfFindDebounce = setTimeout(async () => {
      const matches = await pdfViewer.searchAllPages(q);
      if (matches === null) return; // superseded by newer keystroke
      state.pdfFindMatches = matches;
      if (matches.length > 0) {
        await jumpToFindMatch(0);
      } else {
        state.findIndex = -1;
        els.findCount.textContent = '0 / 0';
      }
    }, 120);
    return;
  }

  clearFindHighlights();
  const q = (query || '').trim();
  const root =
    cat === 'word'
      ? state.wordMode === 'layout'
        ? els.wordLayoutHost
        : els.wordReaderHost
      : cat === 'markdown'
        ? state.mdMode === 'preview'
          ? els.mdPreviewHost
          : els.mdRawHost
        : null;
  if (!q || !root) return;

  const qLower = q.toLowerCase();
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, {
    acceptNode(node) {
      if (!node.nodeValue || !node.nodeValue.trim()) return NodeFilter.FILTER_REJECT;
      const p = node.parentElement;
      if (!p || p.closest('style, script, math')) return NodeFilter.FILTER_REJECT;
      return NodeFilter.FILTER_ACCEPT;
    },
  });
  const textNodes = [];
  let cur;
  while ((cur = walker.nextNode())) {
    if (cur.nodeValue.toLowerCase().includes(qLower)) textNodes.push(cur);
  }

  const hits = [];
  for (const tn of textNodes) {
    const val = tn.nodeValue;
    const lower = val.toLowerCase();
    const frag = document.createDocumentFragment();
    let idx = 0;
    let pos;
    while ((pos = lower.indexOf(qLower, idx)) !== -1) {
      if (pos > idx) frag.appendChild(document.createTextNode(val.slice(idx, pos)));
      const mark = document.createElement('mark');
      mark.className = 'ov-find-hit';
      mark.textContent = val.slice(pos, pos + q.length);
      frag.appendChild(mark);
      hits.push(mark);
      idx = pos + q.length;
      if (hits.length >= 500) break;
    }
    if (idx < val.length) frag.appendChild(document.createTextNode(val.slice(idx)));
    tn.parentNode?.replaceChild(frag, tn);
    if (hits.length >= 500) break;
  }

  state.findMatches = hits;
  if (hits.length > 0) jumpToFindMatch(0);
  else els.findCount.textContent = '0 / 0';
}

async function jumpToFindMatch(targetIdx) {
  if (state.currentFile?.category === 'pdf') {
    const matches = state.pdfFindMatches;
    if (!matches.length) return;
    const nextIdx = ((targetIdx % matches.length) + matches.length) % matches.length;
    state.findIndex = nextIdx;
    const hit = matches[nextIdx];
    els.findCount.textContent = `${nextIdx + 1}/${matches.length} · p.${hit.pageNum}`;
    await pdfViewer.jumpToSearchMatch(hit);
    return;
  }

  const hits = state.findMatches;
  if (!hits.length) return;
  if (state.findIndex >= 0 && hits[state.findIndex]) hits[state.findIndex].classList.remove('current');
  const nextIdx = ((targetIdx % hits.length) + hits.length) % hits.length;
  state.findIndex = nextIdx;
  const el = hits[nextIdx];
  el.classList.add('current');
  const chunk = el.closest('.docx-chunk');
  if (chunk) chunk.style.contentVisibility = 'visible';
  el.scrollIntoView({ behavior: 'smooth', block: 'center' });
  els.findCount.textContent = `${nextIdx + 1} / ${hits.length}`;
}

function openFindBar() {
  els.findBar.classList.remove('hidden');
  const cat = state.currentFile?.category;
  els.btnPdfFind?.classList.toggle('active', cat === 'pdf');
  els.btnMdFind?.classList.toggle('active', cat === 'markdown');
  els.btnWordFind?.classList.toggle('active', cat === 'word');
  els.findInput.focus();
  els.findInput.select();
}

// ---------- Document Renderers ----------
async function renderCurrentFile() {
  const file = state.currentFile;
  if (!file) return;

  closeFindBar();
  hideSelectionPopover();
  getProHook('onFileChanged')?.(file);
  state.lastSelection = null;
  pdfViewer.destroy();
  cleanupPpt();
  hideAllViews();
  updateHeaderForFile(file);
  els.docSubbar.classList.remove('hidden');

  try {
    if (file.category === 'pdf') {
      await renderPdf(file);
    } else if (file.category === 'markdown') {
      renderMarkdown(file);
    } else if (file.category === 'word') {
      await renderWord(file);
    } else if (file.category === 'excel') {
      await renderExcel(file);
    } else if (file.category === 'ppt') {
      await renderPpt(file);
    }
    setLoading(false);
  } catch (err) {
    showError(err.message || String(err));
  }
}

async function renderPdf(file) {
  els.pdfControls.classList.remove('hidden');
  els.pdfView.classList.remove('hidden');
  els.pdfOutline.classList.add('hidden');
  state.pdfOutlineItems = [];
  updatePdfThemeButton();
  setLoading(true, t('renderingPdf'));
  await pdfViewer.load(file.buffer);
}

function populateMdOutline(headings) {
  state.mdHeadings = headings || [];
  els.mdOutline.innerHTML = '';
  if (!state.mdHeadings.length) {
    els.mdOutline.classList.add('hidden');
    return;
  }
  const ph = document.createElement('option');
  ph.value = '';
  ph.textContent = t('outlineLabel', state.mdHeadings.length);
  els.mdOutline.appendChild(ph);
  for (const h of state.mdHeadings) {
    const opt = document.createElement('option');
    opt.value = h.id;
    const indent = h.level > 1 ? '\u00A0\u00A0'.repeat(Math.min(h.level - 1, 3)) : '';
    opt.textContent = `${indent}${h.text}`;
    els.mdOutline.appendChild(opt);
  }
  els.mdOutline.classList.remove('hidden');
}

function renderMarkdown(file) {
  els.mdControls.classList.remove('hidden');
  els.mdView.classList.remove('hidden');
  const isPlain = file.ext === '.txt';
  els.btnMdPreview.classList.toggle('active', state.mdMode === 'preview');
  els.btnMdRaw.classList.toggle('active', state.mdMode === 'raw');
  els.mdPreviewHost.classList.toggle('hidden', state.mdMode !== 'preview');
  els.mdRawHost.classList.toggle('hidden', state.mdMode !== 'raw');

  const { headings, charCount } = renderMarkdownDocument(file.textContent || '', {
    previewHost: els.mdPreviewHost,
    rawHost: els.mdRawHost,
    isPlainText: isPlain,
  });
  state.mdCharCount = charCount;
  populateMdOutline(headings);
  els.mdStats.textContent = t('charsStat', charCount);
  els.mdStats.classList.remove('hidden');
}

function populateWordOutline(headings) {
  state.wordHeadings = headings || [];
  els.wordOutline.innerHTML = '';
  if (!state.wordHeadings.length) {
    els.wordOutline.classList.add('hidden');
    return;
  }
  const ph = document.createElement('option');
  ph.value = '';
  ph.textContent = t('outlineLabel', state.wordHeadings.length);
  els.wordOutline.appendChild(ph);
  for (const h of state.wordHeadings) {
    const opt = document.createElement('option');
    opt.value = h.id;
    const indent = h.level > 1 ? '\u00A0\u00A0'.repeat(Math.min(h.level - 1, 3)) : '';
    opt.textContent = `${indent}${h.text}`;
    els.wordOutline.appendChild(opt);
  }
  els.wordOutline.classList.remove('hidden');
}

async function renderWord(file) {
  els.wordControls.classList.remove('hidden');
  els.wordView.classList.remove('hidden');
  els.btnWordLayout.classList.toggle('active', state.wordMode === 'layout');
  els.btnWordReader.classList.toggle('active', state.wordMode === 'reader');
  els.wordStats.classList.add('hidden');
  els.wordOutline.classList.add('hidden');

  if (state.wordMode === 'layout') {
    els.wordLayoutHost.classList.remove('hidden');
    els.wordReaderHost.classList.add('hidden');
    els.wordLayoutHost.innerHTML = '';

    const prep = await preprocessDocxOmml(file.buffer.slice(0), document);
    const renderOpts = {
      className: 'docx',
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: false,
      breakPages: true,
      useBase64URL: true,
      renderHeaders: true,
      renderFooters: true,
      renderFootnotes: true,
      renderEndnotes: true,
      renderAltChunks: true,
      experimental: true,
    };

    const wordDoc = await docxPreview.parseAsync(prep.patchedData, renderOpts);
    const imageCache = new Map();
    const loadTypedImageUrl = async (part, id) => {
      if (!part || !id) return null;
      try {
        const resolvedPath = wordDoc.getPathById(part, id);
        if (!resolvedPath) return null;
        if (imageCache.has(resolvedPath)) return imageCache.get(resolvedPath);
        const b64 = await wordDoc._package.load(resolvedPath, 'base64');
        if (!b64) return null;
        const url = `data:${mimeForImagePath(resolvedPath)};base64,${b64}`;
        imageCache.set(resolvedPath, url);
        return url;
      } catch {
        return null;
      }
    };
    wordDoc.loadDocumentImage = (id, part) => loadTypedImageUrl(part ?? wordDoc.documentPart, id);
    wordDoc.loadNumberingImage = (id) => loadTypedImageUrl(wordDoc.numberingPart, id);

    const renderedNodes = await docxPreview.renderDocument(wordDoc, renderOpts);
    if (Array.isArray(renderedNodes)) {
      els.wordLayoutHost.innerHTML = '';
      for (const n of renderedNodes) els.wordLayoutHost.appendChild(n);
    }
    hydrateOmmlPlaceholders(els.wordLayoutHost, document, prep.mathMap, prep.nonce);
    sanitizeDocxDom(els.wordLayoutHost);
    for (const img of els.wordLayoutHost.querySelectorAll('img')) {
      img.decoding = 'async';
      img.style.maxWidth = '100%';
      if (!img.style.height || img.style.height === 'auto') img.style.height = 'auto';
    }
    chunkDocxArticles(els.wordLayoutHost, document);

    const { headings, pages, wordsApprox } = extractWordOutlineAndStats(els.wordLayoutHost);
    state.wordMetaStats = { pages, wordsApprox, eqs: prep.totalOmathCount || 0 };
    populateWordOutline(headings);
    els.wordStats.textContent = t('wordStatsFmt', pages, wordsApprox, prep.totalOmathCount || 0);
    els.wordStats.classList.remove('hidden');

    if (state.wordAutoFit) applyWordFitWidth();
    else applyWordZoom();
  } else {
    els.wordLayoutHost.classList.add('hidden');
    els.wordReaderHost.classList.remove('hidden');
    els.wordReaderHost.innerHTML = '';
    const result = await mammoth.convertToHtml({ arrayBuffer: file.buffer.slice(0) });
    els.wordReaderHost.innerHTML = result.value || '';
    sanitizeDocxDom(els.wordReaderHost);
    const { headings, wordsApprox } = extractWordOutlineAndStats(els.wordReaderHost);
    state.wordMetaStats = { pages: 0, wordsApprox, eqs: 0 };
    populateWordOutline(headings);
    els.wordStats.textContent = t('charsStat', wordsApprox);
    els.wordStats.classList.remove('hidden');
    state.wordZoom = 1;
    applyWordZoom();
  }
}

function applyWordFitWidth() {
  if (state.wordMode === 'reader') {
    state.wordZoom = 1;
    applyWordZoom();
    return;
  }
  const firstPage = els.wordLayoutHost.querySelector('section.docx');
  if (!firstPage) return;
  const pageWidth = firstPage.offsetWidth || 794;
  const availWidth = Math.max(240, els.wordLayoutHost.clientWidth - 28);
  state.wordZoom = Number(Math.min(1.15, Math.max(0.35, availWidth / pageWidth)).toFixed(2));
  state.wordAutoFit = true;
  applyWordZoom();
}

function applyWordZoom() {
  els.btnWordZoomFit.textContent = `${Math.round(state.wordZoom * 100)}%`;
  if (state.wordMode === 'reader') {
    els.wordReaderHost.style.fontSize = `${Math.round(14 * state.wordZoom)}px`;
    return;
  }
  const wrapper = els.wordLayoutHost.querySelector('.docx-wrapper');
  if (wrapper) wrapper.style.zoom = String(state.wordZoom);
}

// Excel
function colIndexToLetter(idx) {
  let s = '';
  let n = idx;
  while (n >= 0) {
    s = String.fromCharCode((n % 26) + 65) + s;
    n = Math.floor(n / 26) - 1;
  }
  return s;
}

async function renderExcel(file) {
  els.excelControls.classList.remove('hidden');
  els.excelView.classList.remove('hidden');
  els.excelFormulaBar.classList.add('hidden');
  els.excelSearch.value = '';
  state.excelFilter = '';
  state.excelRowLimit = 500;
  state.excelSortCol = -1;
  state.excelSortDir = 0;
  state.selectedCellText = '';
  state.selectedCellAddr = '';
  state.selectedCellSheet = '';
  state.excelZoom = 1;

  let wb;
  if (file.renderExt === '.csv' || file.renderExt === '.tsv') {
    wb = XLSX.read(file.csvText || '', { type: 'string' });
    state.excelStyles = null;
  } else {
    wb = XLSX.read(new Uint8Array(file.buffer), { type: 'array', cellDates: true });
    state.excelStyles =
      file.renderExt === '.xlsx' || file.renderExt === '.xlsm' ? await parseXlsxStyles(file.buffer) : null;
  }
  state.workbook = wb;
  state.activeSheet = wb.SheetNames[0] || '';
  updateExcelModeButtons();
  renderExcelTabs();
  renderActiveSheet();
}

function updateExcelModeButtons() {
  const hasStyles = Boolean(state.excelStyles);
  const useStyled = hasStyles && state.excelStyledMode;
  els.btnExcelStyled.classList.toggle('active', useStyled);
  els.btnExcelPlain.classList.toggle('active', !useStyled);
  els.btnExcelStyled.disabled = !hasStyles;
}

function applyExcelZoom() {
  els.btnExcelZoomFit.textContent = `${Math.round(state.excelZoom * 100)}%`;
  const table = els.excelGridWrap.querySelector('table.excel-table');
  if (table) table.style.zoom = String(state.excelZoom);
}

function renderExcelTabs() {
  els.excelTabs.innerHTML = '';
  for (const name of state.workbook?.SheetNames || []) {
    const btn = document.createElement('button');
    btn.className = 'sheet-tab';
    if (name === state.activeSheet) btn.classList.add('active');
    btn.textContent = name;
    btn.onclick = () => {
      state.activeSheet = name;
      state.excelRowLimit = 500;
      state.excelSortCol = -1;
      state.excelSortDir = 0;
      renderExcelTabs();
      renderActiveSheet();
    };
    els.excelTabs.appendChild(btn);
  }
}

function renderActiveSheet() {
  const wb = state.workbook;
  if (!wb || !state.activeSheet) return;
  const sheet = wb.Sheets[state.activeSheet];
  if (!sheet || !sheet['!ref']) {
    els.excelGridWrap.innerHTML = '<div class="empty-list-msg">Empty sheet</div>';
    els.excelStats.textContent = '0';
    els.excelMoreBar.classList.add('hidden');
    return;
  }

  const sheetStyle =
    state.excelStyledMode && state.excelStyles ? state.excelStyles.sheets.get(state.activeSheet) || null : null;
  const useStyled = Boolean(sheetStyle);
  els.excelGridWrap.classList.toggle('excel-styled-wrap', useStyled);

  const range = XLSX.utils.decode_range(sheet['!ref']);
  // P2 fix: include styled empty cells with borders/fills just like Excel
  if (useStyled) {
    if (sheetStyle.maxStyledRow > range.e.r) range.e.r = Math.min(sheetStyle.maxStyledRow, range.e.r + 30);
    if (sheetStyle.maxStyledCol > range.e.c) range.e.c = Math.min(sheetStyle.maxStyledCol, range.e.c + 15);
  }
  const totalRows = range.e.r - range.s.r + 1;
  const totalCols = Math.min(range.e.c - range.s.c + 1, 100);
  const filter = state.excelFilter.trim().toLowerCase();
  const isSorted = state.excelSortCol >= 0 && state.excelSortDir !== 0;

  const visibleCols = [];
  for (let cOffset = 0; cOffset < totalCols; cOffset++) {
    const c = range.s.c + cOffset;
    if (useStyled && sheetStyle.cols.get(c)?.hidden) continue;
    visibleCols.push(c);
  }

  const mergeMap = new Map();
  const skipSet = new Set();
  if (!filter && !isSorted && Array.isArray(sheet['!merges'])) {
    for (const m of sheet['!merges']) {
      mergeMap.set(`${m.s.r},${m.s.c}`, { rowspan: m.e.r - m.s.r + 1, colspan: m.e.c - m.s.c + 1 });
      for (let r = m.s.r; r <= m.e.r; r++) {
        for (let c = m.s.c; c <= m.e.c; c++) {
          if (r !== m.s.r || c !== m.s.c) skipSet.add(`${r},${c}`);
        }
      }
    }
  }

  const table = document.createElement('table');
  table.className = 'excel-table';
  if (useStyled) {
    table.classList.add('excel-styled');
    if (!sheetStyle.showGridLines) table.classList.add('no-gridlines');
    if (state.excelStyles?.baseFont) applyFontToElement(table, state.excelStyles.baseFont);
    const colgroup = document.createElement('colgroup');
    const rowNumCol = document.createElement('col');
    rowNumCol.style.width = '42px';
    colgroup.appendChild(rowNumCol);
    let totalWidthPx = 42;
    for (const c of visibleCols) {
      const col = document.createElement('col');
      const w = sheetStyle.cols.get(c)?.widthPx || sheetStyle.defaultColWidthPx || 84;
      col.style.width = `${w}px`;
      totalWidthPx += w;
      colgroup.appendChild(col);
    }
    table.style.width = `${totalWidthPx}px`;
    table.appendChild(colgroup);
  }

  const thead = document.createElement('thead');
  const headTr = document.createElement('tr');
  const corner = document.createElement('th');
  corner.className = 'row-num corner-cell';
  corner.textContent = '#';
  headTr.appendChild(corner);

  for (const c of visibleCols) {
    const th = document.createElement('th');
    th.className = 'sortable-th';
    const arrow = state.excelSortCol === c ? (state.excelSortDir === 1 ? ' ▲' : ' ▼') : '';
    th.textContent = colIndexToLetter(c) + arrow;
    th.onclick = () => {
      if (state.excelSortCol !== c) {
        state.excelSortCol = c;
        state.excelSortDir = 1;
      } else if (state.excelSortDir === 1) {
        state.excelSortDir = -1;
      } else {
        state.excelSortCol = -1;
        state.excelSortDir = 0;
      }
      renderActiveSheet();
    };
    headTr.appendChild(th);
  }
  thead.appendChild(headTr);
  table.appendChild(thead);

  let rowIndices = [];
  for (let rOffset = 0; rOffset < totalRows; rOffset++) {
    const r = range.s.r + rOffset;
    if (useStyled && sheetStyle.rows.get(r)?.hidden && !filter) continue;
    rowIndices.push(r);
  }

  if (isSorted && rowIndices.length > 1) {
    const [headerRow, ...bodyRows] = rowIndices;
    const sortC = state.excelSortCol;
    const dir = state.excelSortDir;
    bodyRows.sort((ra, rb) => {
      const ca = sheet[XLSX.utils.encode_cell({ r: ra, c: sortC })];
      const cb = sheet[XLSX.utils.encode_cell({ r: rb, c: sortC })];
      const va = ca ? (ca.t === 'n' ? ca.v : XLSX.utils.format_cell(ca)) : '';
      const vb = cb ? (cb.t === 'n' ? cb.v : XLSX.utils.format_cell(cb)) : '';
      if (typeof va === 'number' && typeof vb === 'number') return (va - vb) * dir;
      return String(va).localeCompare(String(vb)) * dir;
    });
    rowIndices = [headerRow, ...bodyRows];
  }

  const tbody = document.createElement('tbody');
  let renderedCount = 0;
  let matchedCount = 0;

  for (const r of rowIndices) {
    if (filter) {
      let hit = false;
      for (const c of visibleCols) {
        const cell = sheet[XLSX.utils.encode_cell({ r, c })];
        if (cell && XLSX.utils.format_cell(cell).toLowerCase().includes(filter)) {
          hit = true;
          break;
        }
      }
      if (!hit) continue;
    }

    matchedCount++;
    if (renderedCount >= state.excelRowLimit) continue;

    const tr = document.createElement('tr');
    if (useStyled) {
      const h = sheetStyle.rows.get(r)?.heightPx || sheetStyle.defaultRowHeightPx;
      if (h) tr.style.height = `${h}px`;
    }
    const rowHeader = document.createElement('td');
    rowHeader.className = 'row-num';
    rowHeader.textContent = String(r + 1);
    tr.appendChild(rowHeader);

    for (const c of visibleCols) {
      const key = `${r},${c}`;
      if (skipSet.has(key)) continue;
      const td = document.createElement('td');
      const merge = mergeMap.get(key);
      if (merge) {
        if (merge.rowspan > 1) td.rowSpan = merge.rowspan;
        if (merge.colspan > 1) td.colSpan = merge.colspan;
      }
      const addr = XLSX.utils.encode_cell({ r, c });
      td.dataset.cellAddr = addr;
      const cell = sheet[addr];
      const formatted = cell ? XLSX.utils.format_cell(cell) : '';
      const richRuns = useStyled ? sheetStyle.cellRichText.get(key) : null;
      if (richRuns?.length) renderRichTextToCell(td, richRuns);
      else if (cell) td.textContent = formatted;
      if (cell && cell.t === 'n') td.classList.add('num-cell');
      if (useStyled) applyExcelCellStyle(td, state.excelStyles, sheetStyle, r, c, merge, cell?.t === 'n');

      td.onclick = () => {
        tbody.querySelector('td.selected-cell')?.classList.remove('selected-cell');
        td.classList.add('selected-cell');
        const displayFormula = cell?.f ? `=${cell.f}` : formatted;
        state.selectedCellText = displayFormula;
        state.selectedCellAddr = addr;
        state.selectedCellSheet = state.activeSheet || '';
        els.excelCellRef.textContent = addr;
        els.excelCellVal.textContent = displayFormula || '(empty)';
        els.excelFormulaBar.classList.remove('hidden');
      };
      tr.appendChild(td);
    }
    tbody.appendChild(tr);
    renderedCount++;
  }

  table.appendChild(tbody);
  els.excelGridWrap.innerHTML = '';
  els.excelGridWrap.appendChild(table);
  applyExcelZoom();

  els.excelStats.textContent = filter ? t('excelFilterFmt', matchedCount, totalRows) : t('excelStatsFmt', totalRows, totalCols);
  els.excelMoreBar.classList.toggle('hidden', matchedCount <= renderedCount);
  if (matchedCount > renderedCount) els.excelMoreInfo.textContent = t('excelMoreFmt', renderedCount, matchedCount);
}

// PowerPoint
function cleanupPpt() {
  if (state.pptxPreviewer) {
    try { state.pptxPreviewer.destroy(); } catch { /* ignore */ }
    state.pptxPreviewer = null;
  }
  els.pptStageHost.innerHTML = '';
  els.pptNotesPanel.classList.add('hidden');
  els.btnPptNotes.classList.add('hidden');
}

async function extractPptSpeakerNotes(buffer) {
  const notes = [];
  try {
    const zip = await JSZip.loadAsync(buffer.slice(0));
    const noteKeys = Object.keys(zip.files)
      .filter((k) => /^ppt\/notesSlides\/notesSlide\d+\.xml$/i.test(k))
      .sort((a, b) => Number(a.match(/(\d+)\.xml$/)?.[1] || 0) - Number(b.match(/(\d+)\.xml$/)?.[1] || 0));
    for (const k of noteKeys) {
      const idx = Number(k.match(/(\d+)\.xml$/)?.[1] || 0);
      const xml = await zip.files[k].async('string');
      const text = [...xml.matchAll(/<a:t[^>]*>([\s\S]*?)<\/a:t>/g)]
        .map((m) => m[1].replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"'))
        .join('')
        .trim();
      if (text) notes.push({ slide: idx, text });
    }
  } catch { /* ignore */ }
  return notes;
}

async function extractPptSlideAspect(buffer) {
  try {
    const zip = await JSZip.loadAsync(buffer.slice(0));
    const presFile = zip.file('ppt/presentation.xml');
    if (!presFile) return 9 / 16;
    const xml = await presFile.async('string');
    const m =
      /<[^>]*sldSz\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/i.exec(xml) ||
      /<[^>]*sldSz\b[^>]*\bcy="(\d+)"[^>]*\bcx="(\d+)"/i.exec(xml);
    if (m) {
      const isCyFirst = /cy="\d+"[^>]*cx="\d+"/i.test(m[0]);
      const cx = Number(isCyFirst ? m[2] : m[1]);
      const cy = Number(isCyFirst ? m[1] : m[2]);
      if (cx > 0 && cy > 0) return cy / cx;
    }
  } catch { /* fallback */ }
  return 9 / 16;
}

function applyPptZoom() {
  els.btnPptZoomFit.textContent = `${Math.round(state.pptZoom * 100)}%`;
  const wrapper = els.pptStageHost.querySelector('.pptx-preview-wrapper');
  if (wrapper) wrapper.style.zoom = String(state.pptZoom);
}

function renderPptNotes() {
  const notes = state.pptNotes || [];
  const hasNotes = notes.length > 0;
  els.btnPptNotes.classList.toggle('hidden', !hasNotes);
  els.btnPptNotes.classList.toggle('active', state.pptShowNotes);
  if (!hasNotes || !state.pptShowNotes) {
    els.pptNotesPanel.classList.add('hidden');
    return;
  }
  els.pptNotesPanel.classList.remove('hidden');
  if (state.pptMode === 'slide') {
    const curSlide = (state.pptxPreviewer?.currentIndex ?? state.pptCurrentIndex) + 1;
    els.pptNotesTitle.textContent = `${t('slideLabel', curSlide)} · ${t('pptNotesTitle')}`;
    const match = notes.find((n) => n.slide === curSlide);
    els.pptNotesBody.textContent = match ? match.text : '—';
  } else {
    els.pptNotesTitle.textContent = `${t('pptNotesTitle')} (${notes.length})`;
    els.pptNotesBody.textContent = notes.map((n) => `[${t('slideLabel', n.slide)}]\n${n.text}`).join('\n\n');
  }
}

async function renderPpt(file) {
  cleanupPpt();
  els.pptControls.classList.remove('hidden');
  els.pptView.classList.remove('hidden');
  els.btnPptList.classList.toggle('active', state.pptMode === 'list');
  els.btnPptSlide.classList.toggle('active', state.pptMode === 'slide');
  els.pptPager.classList.toggle('hidden', state.pptMode !== 'slide');
  state.pptZoom = 1;

  const aspect = await extractPptSlideAspect(file.buffer);
  const availWidth = Math.max(300, els.pptStageHost.clientWidth - 36);
  const slideWidth = Math.min(1280, availWidth);
  const slideHeight = Math.round(slideWidth * aspect);

  const previewer = initPptxPreview(els.pptStageHost, {
    width: slideWidth,
    height: slideHeight,
    mode: state.pptMode,
  });
  state.pptxPreviewer = previewer;
  await previewer.preview(file.buffer.slice(0));
  state.pptSlideCount = previewer.slideCount || 0;
  state.pptCurrentIndex = previewer.currentIndex || 0;
  state.pptNotes = await extractPptSpeakerNotes(file.buffer);
  applyPptZoom();
  updatePptPager();
  renderPptNotes();
}

function updatePptPager() {
  const total = state.pptSlideCount || 0;
  const cur = total > 0 ? (state.pptxPreviewer?.currentIndex ?? state.pptCurrentIndex) + 1 : 0;
  els.pptPageLabel.textContent = `${cur} / ${total}`;
  els.btnPptPrev.disabled = cur <= 1;
  els.btnPptNext.disabled = cur >= total;
  if (state.pptShowNotes) renderPptNotes();
}

// ---------- Cross-Host Selection Quoting (Clean Free Surface) ----------
async function copyTextSafe(text) {
  try {
    if (navigator.clipboard?.writeText) {
      await navigator.clipboard.writeText(text);
      return true;
    }
  } catch { /* fallback */ }
  try {
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.style.position = 'fixed';
    ta.style.opacity = '0';
    document.body.appendChild(ta);
    ta.select();
    const ok = document.execCommand('copy');
    document.body.removeChild(ta);
    return ok;
  } catch {
    return false;
  }
}

function isNodeInsideViewer(node) {
  if (!node) return false;
  const el = node.nodeType === 1 ? node : node.parentElement;
  if (!el) return false;
  return Boolean(
    el.closest('#pdf-view') ||
    el.closest('#md-view') ||
    el.closest('#word-view') ||
    el.closest('#excel-view') ||
    el.closest('#ppt-view')
  );
}

function getWordLocationForNode(node) {
  const el = node && node.nodeType === 1 ? node : node?.parentElement;
  if (!el) return '';
  const parts = [];
  if (state.wordMode === 'layout') {
    const sec = el.closest('section.docx');
    if (sec) {
      const sections = Array.from(els.wordLayoutHost.querySelectorAll('section.docx'));
      const pageIdx = sections.indexOf(sec);
      if (pageIdx >= 0) parts.push(t('pageLabel', pageIdx + 1));
    }
  }
  let nearestHeading = '';
  for (const h of state.wordHeadings || []) {
    if (!h?.element || !h.element.isConnected) continue;
    const pos = h.element.compareDocumentPosition(el);
    if (
      h.element === el ||
      (pos & Node.DOCUMENT_POSITION_CONTAINED_BY) !== 0 ||
      (pos & Node.DOCUMENT_POSITION_FOLLOWING) !== 0
    ) {
      nearestHeading = h.text;
    } else {
      break;
    }
  }
  if (nearestHeading) parts.push(nearestHeading.length > 26 ? `${nearestHeading.slice(0, 26)}…` : nearestHeading);
  return parts.join(' · ');
}

function getExcelLocationForNode(node) {
  const el = node && node.nodeType === 1 ? node : node?.parentElement;
  const td = el?.closest('td[data-cell-addr]');
  const addr = td?.dataset?.cellAddr || state.selectedCellAddr || '';
  const sheet = state.activeSheet || state.selectedCellSheet || '';
  if (sheet && addr) return `${sheet}!${addr}`;
  return sheet || addr;
}

function getPptLocationForNode(node) {
  if (state.pptMode === 'slide') return t('slideLabel', (state.pptxPreviewer?.currentIndex ?? state.pptCurrentIndex) + 1);
  const el = node && node.nodeType === 1 ? node : node?.parentElement;
  const wrapper = els.pptStageHost.querySelector('.pptx-preview-wrapper');
  if (el && wrapper) {
    const slides = Array.from(wrapper.children).filter((c) => c.nodeType === 1);
    for (let i = 0; i < slides.length; i++) {
      if (slides[i] === el || slides[i].contains(el)) return t('slideLabel', i + 1);
    }
  }
  const fallback = (state.pptxPreviewer?.currentIndex ?? state.pptCurrentIndex) + 1;
  return fallback > 0 ? t('slideLabel', fallback) : '';
}

function captureActiveSelection() {
  const file = state.currentFile;
  if (!file) return null;
  const sel = window.getSelection();
  if (!sel || sel.rangeCount === 0 || sel.isCollapsed) return null;
  const rawText = sel.toString() || '';
  const text = file.category === 'pdf' ? cleanPdfSelectionText(rawText) : rawText.trim();
  if (!text) return null;
  const range = sel.getRangeAt(0);
  if (!isNodeInsideViewer(range.startContainer) && !isNodeInsideViewer(range.endContainer)) return null;

  let location = '';
  if (file.category === 'pdf') location = pdfViewer.getLocationForNode(range.startContainer, (n) => t('pageLabel', n));
  else if (file.category === 'markdown') location = getMarkdownLocationForNode(range.startContainer, state.mdHeadings);
  else if (file.category === 'word') location = getWordLocationForNode(range.startContainer);
  else if (file.category === 'excel') location = getExcelLocationForNode(range.startContainer);
  else if (file.category === 'ppt') location = getPptLocationForNode(range.startContainer);

  const rect = range.getBoundingClientRect();
  return {
    text: text.slice(0, 2400),
    location,
    rect,
    filePath: file.filePath || '',
    fileName: file.fileName || '',
    category: file.category,
  };
}

function hideSelectionPopover() {
  els.selectionPopover.classList.add('hidden');
}

function updateSelectionPopover() {
  const captured = captureActiveSelection();
  if (!captured || (!captured.rect.width && !captured.rect.height)) {
    hideSelectionPopover();
    return;
  }
  state.lastSelection = captured;

  // Clean Free popover: show "Quote to Prompt" on pill-capable hosts; only show "Ask AI Now" on sendMessage-only hosts
  const showPillPrimary = state.canUpdateContext || !state.canSendMessage;
  els.btnPopQuote.classList.toggle('hidden', !showPillPrimary);
  els.btnPopSend.classList.toggle('hidden', showPillPrimary || !state.canSendMessage);

  const pop = els.selectionPopover;
  pop.classList.remove('hidden');
  const popW = pop.offsetWidth || 200;
  const popH = pop.offsetHeight || 34;
  const vw = window.innerWidth;
  const vh = window.innerHeight;
  let left = captured.rect.left + captured.rect.width / 2 - popW / 2;
  left = Math.max(8, Math.min(vw - popW - 8, left));
  let top = captured.rect.top - popH - 8;
  if (top < 74) top = Math.min(vh - popH - 8, captured.rect.bottom + 8);
  pop.style.left = `${Math.round(left)}px`;
  pop.style.top = `${Math.round(top)}px`;
}

function truncateVisual(str, maxUnits) {
  const s = String(str || '').trim();
  if (!s) return '';
  let units = 0;
  let out = '';
  for (const ch of s) {
    const w = ch.charCodeAt(0) > 255 ? 1 : 0.56;
    if (units + w > maxUnits) return `${out.trimEnd()}…`;
    out += ch;
    units += w;
  }
  return out;
}

function compactDocName(fileName) {
  const stem = String(fileName || 'Doc').replace(
    /\.(pdf|docx?|xlsx?|xlsm|csv|tsv|ods|pptx?|md|markdown|mdx|txt)$/i,
    ''
  );
  return truncateVisual(stem || fileName || 'Doc', 7);
}

function compactLocationTag(location) {
  const loc = String(location || '').trim();
  if (!loc) return '';
  const zhPage = loc.match(/第\s*(\d+)\s*页/);
  if (zhPage) return `P${zhPage[1]}`;
  const enPage = loc.match(/\bp\.\s*(\d+)/i);
  if (enPage) return `P${enPage[1]}`;
  const slide = loc.match(/Slide\s*(\d+)/i);
  if (slide) return `S${slide[1]}`;
  const cell = loc.match(/!([A-Z]+\d+)$/i);
  if (cell) return cell[1].toUpperCase();
  return '';
}

function compactSnippet(excerpt) {
  const clean = String(excerpt || '')
    .replace(/\s+/g, ' ')
    .replace(/^[-•*>\s"'“”「」【】\[\]()（）]+/, '')
    .trim();
  return truncateVisual(clean, 6);
}

function buildQuoteEntry({ file, text, location }) {
  const fileRef = file.filePath || file.fileName;
  const fileName = file.fileName || 'Document';
  const cleanExcerpt = (text || '').trim().slice(0, 2400);
  const singleLine = cleanExcerpt.replace(/\s+/g, ' ');

  const shortDoc = compactDocName(fileName);
  const locTag = compactLocationTag(location);
  const snippet = compactSnippet(singleLine);

  const labelParts = [shortDoc];
  if (locTag) labelParts.push(locTag);
  if (snippet) labelParts.push(snippet);
  else if (!locTag && location) labelParts.push(truncateVisual(location, 6.5));
  const label = labelParts.join(' · ');

  const descHead = location ? `${fileName} · ${location}` : fileName;
  const description = cleanExcerpt
    ? `${descHead}\n${singleLine.slice(0, 180)}${singleLine.length > 180 ? '…' : ''}`
    : descHead;

  const lines = [t('quoteHeader'), `- ${t('quoteFieldFile')}: ${fileRef}`];
  if (location) lines.push(`- ${t('quoteFieldLoc')}: ${location}`);
  if (cleanExcerpt) {
    lines.push(`- ${t('quoteFieldExcerpt')}:`);
    lines.push(`> ${cleanExcerpt.replace(/\n+/g, '\n> ')}`);
  }
  const contextText = lines.join('\n');

  const sourceTag = location ? `${fileName} (${location})` : fileName;
  const clipboardText = cleanExcerpt
    ? `> ${cleanExcerpt.replace(/\n+/g, '\n> ')}\n\n(${t('quoteSourcePrefix')}: ${sourceTag} | ${t('quotePathPrefix')}: ${fileRef})`
    : `(${t('quoteSourcePrefix')}: ${sourceTag} | ${t('quotePathPrefix')}: ${fileRef})`;

  return {
    id: `${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
    filePath: file.filePath || '',
    fileName,
    location,
    excerpt: cleanExcerpt,
    label,
    description,
    contextText,
    clipboardText,
  };
}

function renderQuoteTray() {
  const customRender = getProHook('renderQuoteTray');
  if (customRender) {
    customRender();
    return;
  }
  const items = state.quotedItems;
  const count = items.length;
  els.quoteTray.classList.toggle('hidden', count === 0);
  els.quoteTrayList.innerHTML = '';

  for (const item of items) {
    const chip = document.createElement('span');
    chip.className = 'quote-chip';
    chip.title = item.description;

    const textSpan = document.createElement('span');
    textSpan.className = 'quote-chip-text';
    textSpan.textContent = item.label;

    const clearBtn = document.createElement('button');
    clearBtn.className = 'quote-chip-clear';
    clearBtn.type = 'button';
    clearBtn.title = t('clearQuoteTitle');
    clearBtn.textContent = '×';
    clearBtn.onclick = (e) => {
      e.stopPropagation();
      clearAllQuotes();
    };

    chip.appendChild(textSpan);
    chip.appendChild(clearBtn);
    els.quoteTrayList.appendChild(chip);
  }
}

async function syncQuotesToHost({ skipPersist = false } = {}) {
  renderQuoteTray();
  if (!skipPersist) {
    getProHook('onBasketChanged')?.(state.quotedItems);
  }
  if (!state.canUpdateContext) return false;
  const customBuilder = getProHook('buildHostContext');
  const content = customBuilder
    ? customBuilder(state.quotedItems)
    : state.quotedItems.map((item) => ({
        type: 'text',
        text: item.contextText,
        _meta: {
          'com.google.antigravity/ui': {
            label: item.label,
            description: item.description,
          },
        },
      }));
  await app.updateModelContext({ content });
  return true;
}

async function clearQuotesSilent() {
  if (!state.quotedItems.length) return;
  state.quotedItems = [];
  try { await syncQuotesToHost(); } catch { /* ignore */ }
}

async function clearAllQuotes() {
  if (!state.quotedItems.length) return;
  state.quotedItems = [];
  try {
    await syncQuotesToHost();
    showToast(t('toastClearedQuote'));
  } catch (err) {
    showToast(err.message);
  }
}

function resolveQuotePayload(source = 'selection') {
  const file = state.currentFile;
  if (!file) return null;
  const liveSel = captureActiveSelection();
  if (liveSel) {
    state.lastSelection = liveSel;
    return buildQuoteEntry({ file, text: liveSel.text, location: liveSel.location });
  }
  if (source !== 'cell' && state.lastSelection && state.lastSelection.filePath === (file.filePath || '') && state.lastSelection.text) {
    return buildQuoteEntry({ file, text: state.lastSelection.text, location: state.lastSelection.location });
  }
  if (file.category === 'pdf') return buildQuoteEntry({ file, text: '', location: t('pageLabel', pdfViewer.currentPage || 1) });
  if (file.category === 'excel' && state.selectedCellAddr) {
    const loc = state.selectedCellSheet ? `${state.selectedCellSheet}!${state.selectedCellAddr}` : state.selectedCellAddr;
    return buildQuoteEntry({ file, text: state.selectedCellText || '(empty)', location: loc });
  }
  if (file.category === 'ppt') {
    const curSlide = (state.pptxPreviewer?.currentIndex ?? state.pptCurrentIndex) + 1;
    const noteMatch = (state.pptNotes || []).find((n) => n.slide === curSlide);
    return buildQuoteEntry({ file, text: noteMatch ? noteMatch.text : '', location: curSlide > 0 ? t('slideLabel', curSlide) : '' });
  }
  return buildQuoteEntry({ file, text: '', location: '' });
}

async function addQuoteToPrompt(source = 'selection') {
  const entry = resolveQuotePayload(source);
  if (!entry) return;
  hideSelectionPopover();

  if (state.canUpdateContext) {
    const proBasket = getProHook('addToBasket');
    state.quotedItems = hasProFeature('multiQuoteBasket') && proBasket ? proBasket(state.quotedItems, entry) : [entry];
    try {
      await syncQuotesToHost();
      state.lastSelection = null;
      showToast(t('toastQuotedPill'));
    } catch (err) {
      showToast(err.message);
    }
    return;
  }

  const ok = await copyTextSafe(entry.clipboardText);
  showToast(ok ? t('toastQuotedCopied') : 'Copy failed');
}

async function sendQuoteDirectlyToChat(source = 'selection') {
  const entry = resolveQuotePayload(source);
  if (!entry) return;
  hideSelectionPopover();
  if (!state.canSendMessage) {
    await copyCurrentQuote(source);
    return;
  }
  try {
    await app.sendMessage({ role: 'user', content: [{ type: 'text', text: entry.contextText }] });
    state.lastSelection = null;
    showToast(t('toastQuotedSent'));
  } catch (err) {
    showToast(err.message);
  }
}

async function copyCurrentQuote(source = 'selection') {
  const entry = resolveQuotePayload(source);
  if (!entry) return;
  hideSelectionPopover();
  const ok = await copyTextSafe(entry.clipboardText);
  showToast(ok ? t('toastCopiedQuote') : 'Copy failed');
}

// ---------- Event Bindings ----------
for (const btn of [els.selectionPopover, els.btnQuoteCell]) {
  btn.addEventListener('mousedown', (e) => e.preventDefault());
}

// Overflow menu
els.btnMoreMenu.onclick = (e) => {
  e.stopPropagation();
  toggleMoreMenu();
};
els.menuAutoFollow.onclick = () => {
  state.autoFollow = !state.autoFollow;
  updateAutoFollowMenu();
  closeMoreMenu();
};
els.menuLang.onclick = () => {
  toggleLocale();
  applyI18n();
  closeMoreMenu();
};
els.menuPrint.onclick = () => {
  closeMoreMenu();
  window.print();
};
els.menuRefresh.onclick = () => {
  closeMoreMenu();
  if (state.currentFile?.filePath) openServerFile(state.currentFile.filePath);
};
els.menuReveal.onclick = () => {
  closeMoreMenu();
  if (state.currentFile?.filePath) callServer('app_reveal_in_explorer', { filePath: state.currentFile.filePath }).catch(() => {});
};
els.menuOpenExt.onclick = () => {
  closeMoreMenu();
  if (state.currentFile?.filePath) callServer('app_open_external', { filePath: state.currentFile.filePath }).catch(() => {});
};
els.menuPro.onclick = () => openProModal();

// Pro modal & hooks
els.btnProBadge.onclick = () => openProModal();
els.btnProModalX.onclick = () => closeProModal();
els.btnProModalClose.onclick = () => closeProModal();
els.proModal.onclick = (e) => { if (e.target === els.proModal) closeProModal(); };
els.btnProModalCta.onclick = async () => {
  const url = getEdition().upgradeUrl || 'https://github.com/YsherLab/citepane#citepane-pro';
  if (state.canOpenLinks) {
    try { await app.openLink({ url }); return; } catch { /* fallback */ }
  }
  await copyTextSafe(url);
  showToast(url);
};
els.btnPdfRegionClip.onclick = () => {
  const hook = getProHook('toggleRegionClip');
  if (hasProFeature('regionClip') && hook) hook(pdfViewer, state.currentFile);
  else openProModal();
};
els.btnBasketPro.onclick = () => { if (!hasProFeature('multiQuoteBasket')) openProModal(); };

// Navigation & Redesigned Drawer Interactions
els.btnDrawer.onclick = () => setDrawerOpen(els.drawer.classList.contains('collapsed'));
els.btnEmptySample.onclick = () => openSamplePaper();

els.tabDrawerTree.onclick = () => setDrawerTab('tree');
els.tabDrawerConv.onclick = () => setDrawerTab('conv');
els.tabDrawerRecent.onclick = () => setDrawerTab('recent');

function updateDrawerSearchFilter(val) {
  state.drawerFilter = val;
  els.btnSearchClear.classList.toggle('hidden', !val);
  if (state.drawerTab === 'tree') renderFileTree();
  else if (state.drawerTab === 'conv') renderConversationDocs();
  else renderRecent();
}

function clearDrawerSearch() {
  els.pathInput.value = '';
  updateDrawerSearchFilter('');
}

els.pathInput.oninput = (e) => updateDrawerSearchFilter(e.target.value);
els.pathInput.onkeydown = (e) => {
  if (e.key === 'Escape') {
    e.preventDefault();
    clearDrawerSearch();
  }
};
els.btnSearchClear.onclick = () => {
  clearDrawerSearch();
  els.pathInput.focus();
};

els.pathForm.onsubmit = async (e) => {
  e.preventDefault();
  const raw = els.pathInput.value.trim();
  if (!raw) return;

  // 1. Pasted document path / file URI / @mention -> open file immediately
  const extractedDoc = extractDocPathFromString(raw);
  if (extractedDoc) {
    clearDrawerSearch();
    await openServerFile(extractedDoc);
    return;
  }

  // 2. Pasted local folder path -> jump File Tree directly to folder
  const cleaned = raw.replace(/^["']|["']$/g, '');
  if (isLikelyPathInput(cleaned)) {
    clearDrawerSearch();
    if (getCategoryFromName(cleaned)) {
      await openServerFile(cleaned);
    } else {
      setDrawerTab('tree');
      await loadDirectory(cleaned);
    }
    return;
  }

  // 3. Plain filename filter: if exactly 1 match in current tab, Enter opens it!
  const filter = getEffectiveFilterQuery();
  if (!filter) return;
  if (state.drawerTab === 'tree' && state.currentDir) {
    const matches = [];
    collectVisibleTreeMatches(state.currentDir, filter, matches);
    if (matches.length === 1) {
      clearDrawerSearch();
      await openServerFile(matches[0]);
    }
  } else if (state.drawerTab === 'conv') {
    const matches = (state.conversationDocs || []).filter(
      (d) => d.fileName.toLowerCase().includes(filter) || (d.filePath || '').toLowerCase().includes(filter)
    );
    if (matches.length === 1) {
      clearDrawerSearch();
      await openServerFile(matches[0].filePath);
    }
  } else if (state.drawerTab === 'recent') {
    const matches = (state.recent || []).filter(
      (d) => d.fileName.toLowerCase().includes(filter) || (d.filePath || '').toLowerCase().includes(filter)
    );
    if (matches.length === 1) {
      clearDrawerSearch();
      await openServerFile(matches[0].filePath);
    }
  }
};

els.btnPlacesMenu.onclick = (e) => {
  e.stopPropagation();
  togglePlacesMenu();
};
els.btnPinDir.onclick = () => togglePinCurrentDir();

// Horizontal mouse-wheel scroll on breadcrumbs
els.treeBreadcrumbs.addEventListener(
  'wheel',
  (e) => {
    if (Math.abs(e.deltaY) > Math.abs(e.deltaX)) {
      els.treeBreadcrumbs.scrollLeft += e.deltaY;
      e.preventDefault();
    }
  },
  { passive: false }
);

els.btnRefreshConv.onclick = async () => { await loadConversation(state.conversation?.id); };
els.btnClearRecent.onclick = async () => {
  try {
    const data = await callServer('app_remove_recent', {});
    state.recent = data.recent || [];
    renderRecent();
  } catch { /* ignore */ }
};

els.btnCopyCell.onclick = async () => {
  if (!state.selectedCellText) return;
  await copyTextSafe(state.selectedCellText);
  showToast(t('toastCopiedQuote'));
};
els.btnCloseCurrent.onclick = () => {
  if (state.currentFile?.filePath) closeSiblingTab(state.currentFile.filePath);
  else clearCurrentPreview();
};
els.btnRestoreTabs.onclick = () => restoreLastClosedTab();

// Smooth mouse-wheel horizontal scroll on open tabs bar
els.siblingTabs.addEventListener(
  'wheel',
  (e) => {
    if (Math.abs(e.deltaY) > Math.abs(e.deltaX)) {
      els.siblingTabs.scrollLeft += e.deltaY;
      e.preventDefault();
    }
  },
  { passive: false }
);

// Quote triggers (popover + Excel cell bar + Alt+Q)
els.btnPopQuote.onclick = () => addQuoteToPrompt('popover');
els.btnPopSend.onclick = () => sendQuoteDirectlyToChat('popover');
els.btnPopCopy.onclick = () => copyCurrentQuote('popover');
els.btnQuoteCell.onclick = () => addQuoteToPrompt('cell');

let selPopoverTimer = null;
function scheduleSelectionPopover() {
  clearTimeout(selPopoverTimer);
  selPopoverTimer = setTimeout(() => updateSelectionPopover(), 30);
}
for (const panel of [els.pdfView, els.mdView, els.wordView, els.excelView, els.pptView]) {
  panel.addEventListener('mouseup', scheduleSelectionPopover);
  panel.addEventListener('keyup', scheduleSelectionPopover);
  panel.addEventListener('scroll', hideSelectionPopover, { passive: true });
}
els.pdfPagesHost.addEventListener('scroll', hideSelectionPopover, { passive: true });
els.wordLayoutHost.addEventListener('scroll', hideSelectionPopover, { passive: true });
document.addEventListener('mousedown', (e) => {
  if (!els.selectionPopover.contains(e.target)) hideSelectionPopover();
  if (!els.moreMenu.contains(e.target) && !els.btnMoreMenu.contains(e.target)) closeMoreMenu();
  if (!els.placesMenu.contains(e.target) && !els.btnPlacesMenu.contains(e.target)) closePlacesMenu();
});
document.addEventListener('selectionchange', () => {
  const sel = window.getSelection();
  if (!sel || sel.isCollapsed) hideSelectionPopover();
});

els.btnErrorDismiss.onclick = () => {
  els.errorState.classList.add('hidden');
  if (!state.currentFile) els.emptyState.classList.remove('hidden');
};

// PDF controls
els.pdfOutline.onchange = (e) => {
  const p = Number(e.target.value);
  if (p > 0) pdfViewer.goToPage(p);
  e.target.selectedIndex = 0;
};
els.btnPdfPrev.onclick = () => pdfViewer.goToPage((pdfViewer.currentPage || 1) - 1);
els.btnPdfNext.onclick = () => pdfViewer.goToPage((pdfViewer.currentPage || 1) + 1);
els.pdfPageInput.onchange = () => pdfViewer.goToPage(Number(els.pdfPageInput.value));
els.btnPdfZoomOut.onclick = () => pdfViewer.setZoom(pdfViewer.scale - 0.15);
els.btnPdfZoomIn.onclick = () => pdfViewer.setZoom(pdfViewer.scale + 0.15);
els.btnPdfZoomFit.onclick = () => pdfViewer.fitWidth();
els.btnPdfTheme.onclick = () => {
  pdfViewer.toggleReadingTheme();
  updatePdfThemeButton();
};
els.btnPdfFind.onclick = () => openFindBar();

// Markdown controls
els.btnMdPreview.onclick = () => { state.mdMode = 'preview'; if (state.currentFile?.category === 'markdown') renderMarkdown(state.currentFile); };
els.btnMdRaw.onclick = () => { state.mdMode = 'raw'; if (state.currentFile?.category === 'markdown') renderMarkdown(state.currentFile); };
els.mdOutline.onchange = (e) => {
  const hit = state.mdHeadings.find((h) => h.id === e.target.value);
  hit?.element?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  e.target.selectedIndex = 0;
};
els.btnMdFind.onclick = () => openFindBar();

// Word controls
els.wordOutline.onchange = (e) => {
  const hit = state.wordHeadings.find((h) => h.id === e.target.value);
  if (hit?.element) {
    const chunk = hit.element.closest('.docx-chunk');
    if (chunk) chunk.style.contentVisibility = 'visible';
    hit.element.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }
  e.target.selectedIndex = 0;
};
els.btnWordFind.onclick = () => openFindBar();
els.btnWordLayout.onclick = () => { if (state.wordMode !== 'layout') { state.wordMode = 'layout'; renderCurrentFile(); } };
els.btnWordReader.onclick = () => { if (state.wordMode !== 'reader') { state.wordMode = 'reader'; renderCurrentFile(); } };
els.btnWordZoomOut.onclick = () => { state.wordAutoFit = false; state.wordZoom = Math.max(0.4, Number((state.wordZoom - 0.1).toFixed(2))); applyWordZoom(); };
els.btnWordZoomIn.onclick = () => { state.wordAutoFit = false; state.wordZoom = Math.min(2.0, Number((state.wordZoom + 0.1).toFixed(2))); applyWordZoom(); };
els.btnWordZoomFit.onclick = () => applyWordFitWidth();

// Find bar controls
els.findInput.oninput = () => runFind(els.findInput.value);
els.findInput.onkeydown = (e) => {
  if (e.key === 'Enter') {
    e.preventDefault();
    jumpToFindMatch(state.findIndex + (e.shiftKey ? -1 : 1));
  } else if (e.key === 'Escape') {
    e.preventDefault();
    closeFindBar();
  }
};
els.btnFindPrev.onclick = () => jumpToFindMatch(state.findIndex - 1);
els.btnFindNext.onclick = () => jumpToFindMatch(state.findIndex + 1);
els.btnFindClose.onclick = () => closeFindBar();

// Excel controls
els.btnExcelStyled.onclick = () => { if (state.excelStyles && !state.excelStyledMode) { state.excelStyledMode = true; updateExcelModeButtons(); renderActiveSheet(); } };
els.btnExcelPlain.onclick = () => { if (state.excelStyledMode) { state.excelStyledMode = false; updateExcelModeButtons(); renderActiveSheet(); } };
els.btnExcelZoomOut.onclick = () => { state.excelZoom = Math.max(0.4, Number((state.excelZoom - 0.1).toFixed(2))); applyExcelZoom(); };
els.btnExcelZoomIn.onclick = () => { state.excelZoom = Math.min(2.5, Number((state.excelZoom + 0.1).toFixed(2))); applyExcelZoom(); };
els.btnExcelZoomFit.onclick = () => { state.excelZoom = 1; applyExcelZoom(); };
let searchDebounce = null;
els.excelSearch.oninput = (e) => {
  clearTimeout(searchDebounce);
  searchDebounce = setTimeout(() => { state.excelFilter = e.target.value; state.excelRowLimit = 500; renderActiveSheet(); }, 150);
};
els.btnExcelMore.onclick = () => { state.excelRowLimit += 1000; renderActiveSheet(); };
els.btnExcelCopy.onclick = async () => {
  const sheet = state.workbook?.Sheets?.[state.activeSheet];
  if (!sheet) return;
  await copyTextSafe(XLSX.utils.sheet_to_csv(sheet, { FS: '\t', blankrows: false }));
  showToast(t('toastCopiedQuote'));
};
els.btnExcelExport.onclick = () => {
  const sheet = state.workbook?.Sheets?.[state.activeSheet];
  if (!sheet) return;
  const csv = '\uFEFF' + XLSX.utils.sheet_to_csv(sheet);
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const baseName = (state.currentFile?.fileName || 'sheet').replace(/\.[^.]+$/, '');
  a.href = url;
  a.download = `${baseName}_${state.activeSheet}.csv`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  showToast(t('toastExportedCsv', a.download));
};

// PPT controls
els.btnPptList.onclick = () => { if (state.pptMode !== 'list') { state.pptMode = 'list'; renderCurrentFile(); } };
els.btnPptSlide.onclick = () => { if (state.pptMode !== 'slide') { state.pptMode = 'slide'; renderCurrentFile(); } };
els.btnPptPrev.onclick = () => { if (state.pptxPreviewer) { state.pptxPreviewer.renderPreSlide(); updatePptPager(); } };
els.btnPptNext.onclick = () => { if (state.pptxPreviewer) { state.pptxPreviewer.renderNextSlide(); updatePptPager(); } };
els.btnPptZoomOut.onclick = () => { state.pptZoom = Math.max(0.4, Number((state.pptZoom - 0.1).toFixed(2))); applyPptZoom(); };
els.btnPptZoomIn.onclick = () => { state.pptZoom = Math.min(2.5, Number((state.pptZoom + 0.1).toFixed(2))); applyPptZoom(); };
els.btnPptZoomFit.onclick = () => { state.pptZoom = 1; applyPptZoom(); };
els.btnPptNotes.onclick = () => { state.pptShowNotes = !state.pptShowNotes; renderPptNotes(); };
els.btnPptNotesClose.onclick = () => { state.pptShowNotes = false; renderPptNotes(); };

// Keyboard & Wheel Shortcuts
window.addEventListener(
  'wheel',
  (e) => {
    if (!(e.ctrlKey || e.metaKey)) return;
    const cat = state.currentFile?.category;
    const step = e.deltaY < 0 ? 0.1 : -0.1;
    if (cat === 'pdf') {
      e.preventDefault();
      pdfViewer.setZoom(pdfViewer.scale + step);
    } else if (cat === 'word') {
      e.preventDefault();
      state.wordAutoFit = false;
      state.wordZoom = Math.min(2.2, Math.max(0.5, Number((state.wordZoom + step).toFixed(2))));
      applyWordZoom();
    } else if (cat === 'excel') {
      e.preventDefault();
      state.excelZoom = Math.min(2.5, Math.max(0.4, Number((state.excelZoom + step).toFixed(2))));
      applyExcelZoom();
    } else if (cat === 'ppt') {
      e.preventDefault();
      state.pptZoom = Math.min(2.5, Math.max(0.4, Number((state.pptZoom + step).toFixed(2))));
      applyPptZoom();
    }
  },
  { passive: false }
);

window.addEventListener('keydown', (e) => {
  if (e.target.tagName === 'INPUT' || e.target.tagName === 'TEXTAREA') return;
  if (e.key === 'Escape') {
    hideSelectionPopover();
    closeMoreMenu();
    closePlacesMenu();
    closeProModal();
  }
  if (e.altKey && !e.ctrlKey && !e.metaKey && e.key.toLowerCase() === 'q') {
    if (state.currentFile) {
      e.preventDefault();
      addQuoteToPrompt('shortcut');
    }
    return;
  }
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
    const cat = state.currentFile?.category;
    if (cat === 'pdf' || cat === 'markdown' || cat === 'word') {
      e.preventDefault();
      openFindBar();
    }
    return;
  }
  if (e.ctrlKey || e.metaKey) {
    const cat = state.currentFile?.category;
    if (e.key === '=' || e.key === '+') {
      if (cat === 'pdf') { e.preventDefault(); pdfViewer.setZoom(pdfViewer.scale + 0.15); }
      else if (cat === 'word') { e.preventDefault(); state.wordAutoFit = false; state.wordZoom = Math.min(2.2, Number((state.wordZoom + 0.1).toFixed(2))); applyWordZoom(); }
      return;
    }
    if (e.key === '-') {
      if (cat === 'pdf') { e.preventDefault(); pdfViewer.setZoom(pdfViewer.scale - 0.15); }
      else if (cat === 'word') { e.preventDefault(); state.wordAutoFit = false; state.wordZoom = Math.max(0.5, Number((state.wordZoom - 0.1).toFixed(2))); applyWordZoom(); }
      return;
    }
    if (e.key === '0') {
      if (cat === 'pdf') { e.preventDefault(); pdfViewer.fitWidth(); }
      else if (cat === 'word') { e.preventDefault(); applyWordFitWidth(); }
      return;
    }
  }
  if (state.currentFile?.category === 'ppt' && state.pptMode === 'slide' && state.pptxPreviewer) {
    if (e.key === 'ArrowLeft' || e.key === 'PageUp') { e.preventDefault(); state.pptxPreviewer.renderPreSlide(); updatePptPager(); }
    else if (e.key === 'ArrowRight' || e.key === 'PageDown' || e.key === ' ') { e.preventDefault(); state.pptxPreviewer.renderNextSlide(); updatePptPager(); }
  }
});

// Drag & Drop + Paste Path
const DROP_EXT_RE = '(?:pdf|md|markdown|mdx|txt|docx|doc|xlsx|xls|xlsm|csv|tsv|ods|pptx|ppt)';

function extractDocPathFromString(raw) {
  if (!raw || typeof raw !== 'string') return '';
  let text = raw.trim();
  if (!text) return '';
  const mention = text.match(/@\[([^\]]+)\]/);
  if (mention) text = mention[1].trim();

  const fileUri = text.match(new RegExp(`file:\\/\\/\\/?([^\\s"'<>#?]+?\\.${DROP_EXT_RE})`, 'i'));
  if (fileUri) {
    let p = fileUri[1];
    try { p = decodeURIComponent(p); } catch { /* ignore */ }
    if (/^[A-Za-z]:/.test(p)) return p.replace(/\//g, '\\');
    if (/^\/[A-Za-z]:/.test(p)) return p.slice(1).replace(/\//g, '\\');
    return '/' + p.replace(/^\/+/, '');
  }

  const unescaped = text.replace(/\\\\/g, '\\');
  const winMatch = unescaped.match(new RegExp(`([A-Za-z]:[\\\\/][^"'\`<>\\r\\n|*?\\t]+?\\.${DROP_EXT_RE})`, 'i'));
  if (winMatch) {
    let p = winMatch[1];
    try { p = decodeURIComponent(p); } catch { /* ignore */ }
    return p.replace(/\//g, '\\');
  }
  const posixMatch = unescaped.match(new RegExp(`(\\/[^"'\`<>\\r\\n|*?\\t]+?\\.${DROP_EXT_RE})`, 'i'));
  if (posixMatch) return posixMatch[1];
  return '';
}

async function handleDroppedDataTransfer(dt) {
  if (!dt) return;
  if (dt.files?.length > 0) {
    await openLocalPickedFile(dt.files[0]);
    return;
  }
  const types = Array.from(dt.types || []);
  for (const tp of ['text/uri-list', 'text/plain', 'text/html', ...types]) {
    let val = '';
    try { val = dt.getData(tp); } catch { continue; }
    const found = extractDocPathFromString(val);
    if (found) {
      await openServerFile(found);
      return;
    }
  }
  showToast(t('toastUnsupportedDrop', types.join(', ')));
}

let dragHideTimer = null;
function showDragOverlayBriefly() {
  els.dragOverlay.classList.remove('hidden');
  clearTimeout(dragHideTimer);
  dragHideTimer = setTimeout(() => els.dragOverlay.classList.add('hidden'), 220);
}
document.addEventListener('dragenter', (e) => { e.preventDefault(); showDragOverlayBriefly(); }, true);
document.addEventListener('dragover', (e) => { e.preventDefault(); showDragOverlayBriefly(); }, true);
document.addEventListener('drop', (e) => {
  e.preventDefault();
  clearTimeout(dragHideTimer);
  els.dragOverlay.classList.add('hidden');
  handleDroppedDataTransfer(e.dataTransfer);
}, true);

window.addEventListener('paste', (e) => {
  const tag = document.activeElement?.tagName;
  if (tag === 'INPUT' || tag === 'TEXTAREA') return;
  const found = extractDocPathFromString(e.clipboardData?.getData('text/plain') || '');
  if (found) {
    e.preventDefault();
    openServerFile(found);
  }
});

els.btnForeignDismiss.onclick = () => { state.pendingForeignPayload = null; els.foreignNotice.classList.add('hidden'); };
els.btnForeignSwitch.onclick = async () => {
  const payload = state.pendingForeignPayload;
  state.pendingForeignPayload = null;
  els.foreignNotice.classList.add('hidden');
  if (payload) await applyIncomingToolPayload(payload, { forceBind: true });
};

let resizeTimer = null;
window.addEventListener('resize', () => {
  clearTimeout(resizeTimer);
  resizeTimer = setTimeout(() => {
    if (state.currentFile?.category === 'pdf' && pdfViewer.autoFit) pdfViewer.fitWidth().catch(() => {});
    else if (state.currentFile?.category === 'word' && state.wordMode === 'layout' && state.wordAutoFit) applyWordFitWidth();
    else if (state.currentFile?.category === 'ppt') renderPpt(state.currentFile).catch(() => {});
  }, 240);
});

// ---------- MCP Apps Host Integration ----------
let lastAppliedTheme = null;
const lastAppliedVars = new Map();
function applyHostTheme(ctx) {
  if (!ctx) return;
  if (ctx.theme && ctx.theme !== lastAppliedTheme) {
    lastAppliedTheme = ctx.theme;
    applyDocumentTheme(ctx.theme);
  }
  const vars = ctx.styles?.variables;
  if (vars && typeof vars === 'object') {
    const changed = {};
    let hasChange = false;
    for (const [k, v] of Object.entries(vars)) {
      if (v === undefined || v === null) continue;
      const sv = String(v);
      if (lastAppliedVars.get(k) !== sv) {
        lastAppliedVars.set(k, sv);
        changed[k] = v;
        hasChange = true;
      }
    }
    if (hasChange) applyHostStyleVariables(changed);
  }
}

app.onhostcontextchanged = (ctx) => applyHostTheme(ctx);

async function applyIncomingToolPayload(sc, { forceBind = false } = {}) {
  applyConversationPayload(sc, { bind: forceBind });
  if (sc.listing) renderDirectory(sc.listing);
  else if (sc.directory) loadDirectory(sc.directory);

  if (Array.isArray(sc.relatedFiles)) {
    for (const rf of sc.relatedFiles) ensureOpenTab(rf, { persist: true });
    renderSiblings();
  }

  if (sc.mode === 'file' && sc.file?.filePath) {
    await openServerFile(sc.file.filePath);
  } else if (sc.mode === 'error') {
    showError(sc.error || 'Failed to open file');
  } else {
    setLoading(false);
    setDrawerOpen(true);
    if (!state.currentFile) els.emptyState.classList.remove('hidden');
  }
}

app.ontoolinput = ({ arguments: args }) => {
  if (args?.file?.resourceUri) {
    openFromFileEntrypoint(args.file);
    return;
  }
  if (args?.conversationId && state.boundConversationId && args.conversationId !== state.boundConversationId && state.currentFile) return;
  if (args?.filePath) setLoading(true, `${t('loadingDoc')} ${args.filePath.split(/[/\\]/).pop()}`);
};

app.ontoolresult = async (result) => {
  const sc = result?.structuredContent;
  if (!sc) return;
  if (sc.edition) applyEditionPayload(sc.edition);

  if (sc.mode === 'file_entrypoint' && sc.fileEntry?.resourceUri) {
    if (sc.recent) {
      state.recent = sc.recent;
      renderRecent();
    }
    await openFromFileEntrypoint(sc.fileEntry, sc.localPath || '');
    return;
  }

  const incomingConvId = sc.conversation?.id || '';
  const isForeignConv = Boolean(state.boundConversationId) && Boolean(incomingConvId) && incomingConvId !== state.boundConversationId;
  if (isForeignConv && state.currentFile) {
    setLoading(false);
    state.pendingForeignPayload = sc;
    const convName = sc.conversation?.title || incomingConvId.slice(0, 8);
    const fileLabel = sc.file?.fileName ? `"${sc.file.fileName}"` : 'document';
    els.foreignNoticeText.textContent = t('foreignUpdated', convName, fileLabel);
    els.foreignNotice.classList.remove('hidden');
    return;
  }

  els.foreignNotice.classList.add('hidden');
  state.pendingForeignPayload = null;
  if (sc.file && !hasProFeature('multiQuoteBasket')) clearQuotesSilent();
  await applyIncomingToolPayload(sc, { forceBind: !state.boundConversationId });
};

// Live file & conversation poll
setInterval(async () => {
  if (!state.connected || state.isBusy || document.hidden) return;
  const fp = state.currentFile?.filePath;
  const dir = state.currentDir;
  const convId = state.conversation?.id;
  if (!fp && !dir && !convId) return;

  try {
    const res = await callServer('app_poll_updates', {
      filePath: fp || undefined,
      directory: dir || undefined,
      conversationId: convId || undefined,
      knownMtimeMs: state.currentFile?.mtimeMs || 0,
      knownLatestMtimeMs: state.latestDirMtimeMs || 0,
      knownTranscriptMtimeMs: state.transcriptMtimeMs || 0,
    });

    if (Array.isArray(res.conversationDocs)) {
      state.conversationDocs = res.conversationDocs;
      if (typeof res.transcriptMtimeMs === 'number') state.transcriptMtimeMs = res.transcriptMtimeMs;
      renderConversationDocs();
    }
    if (state.autoFollow) {
      if (res.fileModified && fp) {
        await openServerFile(fp, { silent: true });
        showToast(t('toastAutoReloaded'));
      } else if (res.latestMtimeMs > state.latestDirMtimeMs) {
        state.latestDirMtimeMs = res.latestMtimeMs;
      }
    }
  } catch { /* ignore */ }
}, 2500);

async function bootstrap() {
  initProFrontend({
    app,
    els,
    state,
    pdfViewer,
    callServer,
    syncQuotesToHost,
    renderQuoteTray,
    applyEditionPayload,
    openProModal,
    closeProModal,
    clearAllQuotes,
    hideSelectionPopover,
    showToast,
    t,
    getLocale,
  });

  detectInitialLocale();
  applyI18n();

  try {
    await app.connect();
    state.connected = true;
    const ctx = app.getHostContext();
    applyHostTheme(ctx);
    if (ctx?.locale) {
      detectInitialLocale(ctx.locale);
      applyI18n();
    }

    const caps = app.getHostCapabilities();
    state.canUpdateContext = Boolean(caps?.updateModelContext);
    state.canSendMessage = Boolean(caps?.message);
    state.canOpenLinks = Boolean(caps?.openLinks);

    if (!state.conversation && !state.quickDirs.length) await loadHome();
    if (!state.currentDir) await loadDirectory();
    await getProHook('onConnected')?.();
  } catch (err) {
    console.warn('MCP App host connect skipped (standalone preview mode):', err);
  }
}

bootstrap();
