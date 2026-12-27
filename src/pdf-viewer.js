import * as pdfjsLib from 'pdfjs-dist/build/pdf.mjs';
import * as pdfjsWorker from 'pdfjs-dist/build/pdf.worker.mjs';

// Bind PDF.js worker synchronously on main thread so strict MCP App CSP
// (`default-src 'none'`, no external worker scripts) works 100% offline.
globalThis.pdfjsWorker = pdfjsWorker;

/**
 * Cleans awkward PDF hard-linebreaks & end-of-line word hyphenation
 * while preserving real paragraph breaks.
 */
export function cleanPdfSelectionText(raw) {
  if (!raw) return '';
  return raw
    .replace(/([A-Za-z])-\s*\r?\n\s*([a-z])/g, '$1$2')
    .replace(/\r\n/g, '\n')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

function base64ToUint8Array(b64) {
  const binary = atob(b64);
  const len = binary.length;
  const out = new Uint8Array(len);
  for (let i = 0; i < len; i++) out[i] = binary.charCodeAt(i);
  return out;
}

const pdfAssetCache = new Map();

function createAssetFactories(loadAssetFn) {
  const fetchBytes = async (kind, name) => {
    const cacheKey = `${kind}:${name}`;
    if (pdfAssetCache.has(cacheKey)) return pdfAssetCache.get(cacheKey);
    const b64 = await loadAssetFn(kind, name);
    const bytes = base64ToUint8Array(b64);
    pdfAssetCache.set(cacheKey, bytes);
    return bytes;
  };

  class McpCMapReaderFactory {
    constructor({ isCompressed = true } = {}) {
      this.isCompressed = isCompressed;
    }
    async fetch({ name }) {
      const fileName = `${name}${this.isCompressed ? '.bcmap' : ''}`;
      const cMapData = await fetchBytes('cmap', fileName);
      return { cMapData, isCompressed: this.isCompressed };
    }
  }

  class McpStandardFontDataFactory {
    async fetch({ filename }) {
      return fetchBytes('font', filename);
    }
  }

  return { McpCMapReaderFactory, McpStandardFontDataFactory };
}

export class CitePanePdfViewer {
  constructor({ host, loadAsset, onPageChange, onOutlineLoaded, onStats }) {
    this.host = host;
    this.loadAsset = loadAsset || null;
    this.onPageChange = onPageChange || (() => {});
    this.onOutlineLoaded = onOutlineLoaded || (() => {});
    this.onStats = onStats || (() => {});

    this.pdfDoc = null;
    this.numPages = 0;
    this.currentPage = 1;
    this.scale = 1.2;
    this.autoFit = true;
    this.basePageWidth = 612;
    this.readingTheme = 'light'; // 'light' | 'sepia' | 'dark'
    this.outline = []; // [{ title, pageNum, level }]

    this.pageSlots = []; // [{ pageNum, shell, canvas, textLayerDiv, baseW, baseH, renderedScale, rendering }]
    this.pageTextCache = new Map(); // pageNum -> lowercase text string for fast cross-page Ctrl+F
    this.activeSearchQuery = '';
    this.activeSearchPage = 0;
    this.activeSearchMatchInPage = -1;

    this.renderObserver = null;
    this.activePageObserver = null;
    this.renderToken = 0;
    this.searchToken = 0;

    // Global mouseup clears PDF.js .selecting lock on all pages
    this._onGlobalMouseUp = () => {
      for (const slot of this.pageSlots) {
        slot.textLayerDiv.classList.remove('selecting');
      }
    };
    window.addEventListener('mouseup', this._onGlobalMouseUp);
  }

  setReadingTheme(theme) {
    const valid = theme === 'dark' ? 'dark' : 'light';
    this.readingTheme = valid;
    if (this.host) this.host.dataset.pdfTheme = valid;
  }

  toggleReadingTheme() {
    const next = this.readingTheme === 'dark' ? 'light' : 'dark';
    this.setReadingTheme(next);
    return next;
  }

  async load(arrayBuffer) {
    this.destroy();
    const myToken = ++this.renderToken;

    const docParams = {
      data: new Uint8Array(arrayBuffer.slice(0)),
      useSystemFonts: true,
      isEvalSupported: false,
      useWorkerFetch: false,
    };

    if (this.loadAsset) {
      const { McpCMapReaderFactory, McpStandardFontDataFactory } = createAssetFactories(this.loadAsset);
      docParams.cMapUrl = 'mcp://cmaps/';
      docParams.cMapPacked = true;
      docParams.CMapReaderFactory = McpCMapReaderFactory;
      docParams.standardFontDataUrl = 'mcp://fonts/';
      docParams.StandardFontDataFactory = McpStandardFontDataFactory;
    }

    const loadingTask = pdfjsLib.getDocument(docParams);
    const pdfDoc = await loadingTask.promise;
    if (myToken !== this.renderToken) {
      await pdfDoc.destroy().catch(() => {});
      return;
    }

    this.pdfDoc = pdfDoc;
    this.numPages = pdfDoc.numPages || 0;
    this.currentPage = 1;
    this.setReadingTheme(this.readingTheme);

    if (this.numPages > 0) {
      const firstPage = await pdfDoc.getPage(1);
      const vp1 = firstPage.getViewport({ scale: 1 });
      this.basePageWidth = vp1.width || 612;
      if (this.autoFit) {
        this.scale = this.computeFitScale(this.basePageWidth);
      }
    }

    this.onStats({ numPages: this.numPages, scale: this.scale });
    await this.buildPageShells();
    this.extractOutline().catch(() => {});
  }

  computeFitScale(pageWidthPts) {
    const avail = Math.max(260, (this.host?.clientWidth || 520) - 28);
    return Number(Math.min(2.2, Math.max(0.5, avail / (pageWidthPts || 612))).toFixed(2));
  }

  async extractOutline() {
    if (!this.pdfDoc) return;
    const raw = await this.pdfDoc.getOutline();
    if (!Array.isArray(raw) || !raw.length) {
      this.outline = [];
      this.onOutlineLoaded([]);
      return;
    }
    const flat = [];
    const walk = async (items, level) => {
      for (const item of items) {
        if (!item?.title) continue;
        let pageNum = 0;
        try {
          let dest = item.dest;
          if (typeof dest === 'string') dest = await this.pdfDoc.getDestination(dest);
          if (Array.isArray(dest) && dest[0]) {
            const idx = await this.pdfDoc.getPageIndex(dest[0]);
            pageNum = idx + 1;
          }
        } catch {
          // skip unresolvable bookmark
        }
        if (pageNum > 0) flat.push({ title: item.title.trim(), pageNum, level });
        if (Array.isArray(item.items) && item.items.length && level < 3) {
          await walk(item.items, level + 1);
        }
        if (flat.length >= 160) return;
      }
    };
    await walk(raw, 1);
    this.outline = flat;
    this.onOutlineLoaded(flat);
  }

  async buildPageShells() {
    this.cleanupObservers();
    this.host.innerHTML = '';
    this.pageSlots = [];

    if (!this.pdfDoc || !this.numPages) return;

    const firstPage = await this.pdfDoc.getPage(1);
    const vp1 = firstPage.getViewport({ scale: 1 });
    const defaultBaseW = vp1.width || 612;
    const defaultBaseH = vp1.height || 792;

    const frag = document.createDocumentFragment();
    for (let p = 1; p <= this.numPages; p++) {
      const shell = document.createElement('div');
      shell.className = 'pdf-page-shell';
      shell.dataset.pageNumber = String(p);
      shell.style.setProperty('--scale-factor', String(this.scale));
      shell.style.width = `${Math.floor(defaultBaseW * this.scale)}px`;
      shell.style.height = `${Math.floor(defaultBaseH * this.scale)}px`;

      const canvas = document.createElement('canvas');
      canvas.className = 'pdf-page-canvas';

      const textLayerDiv = document.createElement('div');
      textLayerDiv.className = 'textLayer';
      // Official PDF.js 2-column selection guard: activating .selecting locks .endOfContent
      textLayerDiv.addEventListener('mousedown', () => {
        textLayerDiv.classList.add('selecting');
      });

      const badge = document.createElement('span');
      badge.className = 'pdf-page-badge';
      badge.textContent = String(p);

      shell.appendChild(canvas);
      shell.appendChild(textLayerDiv);
      shell.appendChild(badge);
      frag.appendChild(shell);

      this.pageSlots.push({
        pageNum: p,
        shell,
        canvas,
        textLayerDiv,
        baseW: defaultBaseW,
        baseH: defaultBaseH,
        renderedScale: 0,
        rendering: false,
        renderPromise: null,
      });
    }
    this.host.appendChild(frag);
    this.attachObservers();

    // Eagerly render pages 1 & 2 for instant first paint
    this.renderPage(1);
    if (this.numPages > 1) this.renderPage(2);
    this.onPageChange(1, this.numPages);
  }

  attachObservers() {
    this.cleanupObservers();

    this.renderObserver = new IntersectionObserver(
      (entries) => {
        for (const entry of entries) {
          if (!entry.isIntersecting) continue;
          const p = Number(entry.target.dataset.pageNumber);
          if (p > 0) this.renderPage(p);
        }
      },
      { root: this.host, rootMargin: '650px 0px' }
    );

    this.activePageObserver = new IntersectionObserver(
      (entries) => {
        let best = null;
        for (const entry of entries) {
          if (!entry.isIntersecting) continue;
          if (!best || entry.intersectionRatio > best.intersectionRatio) best = entry;
        }
        if (best) {
          const p = Number(best.target.dataset.pageNumber);
          if (p && p !== this.currentPage) {
            this.currentPage = p;
            this.onPageChange(p, this.numPages);
          }
        }
      },
      { root: this.host, threshold: [0.2, 0.5, 0.75] }
    );

    for (const slot of this.pageSlots) {
      this.renderObserver.observe(slot.shell);
      this.activePageObserver.observe(slot.shell);
    }
  }

  async renderPage(pageNum) {
    const slot = this.pageSlots[pageNum - 1];
    if (!slot || !this.pdfDoc) return;
    if (slot.renderedScale === this.scale) return;
    if (slot.rendering && slot.renderPromise) return slot.renderPromise;

    const myToken = this.renderToken;
    const targetScale = this.scale;
    slot.rendering = true;

    const task = (async () => {
      try {
        const page = await this.pdfDoc.getPage(pageNum);
        if (myToken !== this.renderToken || targetScale !== this.scale) return;

        const vp1 = page.getViewport({ scale: 1 });
        slot.baseW = vp1.width || slot.baseW;
        slot.baseH = vp1.height || slot.baseH;

        const viewport = page.getViewport({ scale: targetScale });
        const dpr = Math.min(window.devicePixelRatio || 1, 2.2);

        slot.shell.style.setProperty('--scale-factor', String(targetScale));
        slot.shell.style.width = `${Math.floor(viewport.width)}px`;
        slot.shell.style.height = `${Math.floor(viewport.height)}px`;

        const canvas = slot.canvas;
        canvas.width = Math.floor(viewport.width * dpr);
        canvas.height = Math.floor(viewport.height * dpr);
        canvas.style.width = `${Math.floor(viewport.width)}px`;
        canvas.style.height = `${Math.floor(viewport.height)}px`;

        const ctx = canvas.getContext('2d', { alpha: false });
        ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
        await page.render({ canvasContext: ctx, viewport }).promise;

        if (myToken !== this.renderToken || targetScale !== this.scale) return;

        // Render selectable text layer + official .endOfContent selection guard
        slot.textLayerDiv.innerHTML = '';
        const textContent = await page.getTextContent();
        if (myToken !== this.renderToken || targetScale !== this.scale) return;

        const textLayer = new pdfjsLib.TextLayer({
          textContentSource: textContent,
          container: slot.textLayerDiv,
          viewport,
        });
        await textLayer.render();

        const endOfContent = document.createElement('div');
        endOfContent.className = 'endOfContent';
        slot.textLayerDiv.appendChild(endOfContent);

        slot.renderedScale = targetScale;

        // Re-apply active cross-page search highlight if present on this page
        if (this.activeSearchQuery) {
          this.applyPageHighlights(
            pageNum,
            this.activeSearchQuery,
            this.activeSearchPage === pageNum ? this.activeSearchMatchInPage : -1
          );
        }
      } catch (err) {
        if (myToken === this.renderToken) {
          console.warn(`PDF page ${pageNum} render warning:`, err);
        }
      } finally {
        slot.rendering = false;
        slot.renderPromise = null;
      }
    })();

    slot.renderPromise = task;
    return task;
  }

  /**
   * Smooth in-place zoom: resizes existing page shells without wiping the DOM
   * or flashing white, then re-renders visible pages cleanly.
   */
  async setZoom(newScale, { autoFit = false } = {}) {
    if (!this.pdfDoc) return;
    const clamped = Number(Math.min(2.8, Math.max(0.5, newScale)).toFixed(2));
    if (clamped === this.scale && this.autoFit === autoFit) return;

    const anchorPage = this.currentPage || 1;
    this.scale = clamped;
    this.autoFit = autoFit;
    this.onStats({ numPages: this.numPages, scale: this.scale });

    for (const slot of this.pageSlots) {
      slot.renderedScale = 0;
      slot.shell.style.setProperty('--scale-factor', String(clamped));
      slot.shell.style.width = `${Math.floor(slot.baseW * clamped)}px`;
      slot.shell.style.height = `${Math.floor(slot.baseH * clamped)}px`;
      slot.canvas.style.width = `${Math.floor(slot.baseW * clamped)}px`;
      slot.canvas.style.height = `${Math.floor(slot.baseH * clamped)}px`;
    }

    // Re-trigger lazy observer & eagerly re-render current + adjacent pages
    this.attachObservers();
    this.goToPage(anchorPage, { instant: true });
    if (anchorPage > 1) this.renderPage(anchorPage - 1);
    if (anchorPage < this.numPages) this.renderPage(anchorPage + 1);
  }

  async fitWidth() {
    if (!this.pdfDoc) return;
    const target = this.computeFitScale(this.basePageWidth);
    await this.setZoom(target, { autoFit: true });
  }

  goToPage(pageNum, { instant = false } = {}) {
    const p = Math.max(1, Math.min(this.numPages || 1, Number(pageNum) || 1));
    const slot = this.pageSlots[p - 1];
    if (!slot) return;
    this.currentPage = p;
    this.onPageChange(p, this.numPages);
    slot.shell.scrollIntoView({ behavior: instant ? 'auto' : 'smooth', block: 'start' });
    this.renderPage(p);
  }

  // ---------- True Cross-Page PDF Search (Canvas-Safe Transparent Highlights!) ----------
  clearSearchHighlights() {
    this.searchToken++;
    this.activeSearchQuery = '';
    this.activeSearchPage = 0;
    this.activeSearchMatchInPage = -1;
    for (const slot of this.pageSlots) {
      this._clearSlotMarks(slot);
    }
  }

  _clearSlotMarks(slot) {
    if (!slot?.textLayerDiv) return;
    for (const mark of slot.textLayerDiv.querySelectorAll('mark.pdf-find-hit')) {
      const parent = mark.parentNode;
      if (!parent) continue;
      parent.replaceChild(document.createTextNode(mark.textContent || ''), mark);
      parent.normalize();
    }
  }

  applyPageHighlights(pageNum, query, activeIdxInPage = -1) {
    const slot = this.pageSlots[pageNum - 1];
    if (!slot?.textLayerDiv) return [];
    this._clearSlotMarks(slot);
    const q = (query || '').trim();
    if (!q) return [];

    const qLower = q.toLowerCase();
    const walker = document.createTreeWalker(slot.textLayerDiv, NodeFilter.SHOW_TEXT, {
      acceptNode(node) {
        if (!node.nodeValue || !node.nodeValue.trim()) return NodeFilter.FILTER_REJECT;
        return NodeFilter.FILTER_ACCEPT;
      },
    });
    const textNodes = [];
    let cur;
    while ((cur = walker.nextNode())) {
      if (cur.nodeValue.toLowerCase().includes(qLower)) textNodes.push(cur);
    }

    const marks = [];
    for (const tn of textNodes) {
      const val = tn.nodeValue;
      const lower = val.toLowerCase();
      const frag = document.createDocumentFragment();
      let idx = 0;
      let pos;
      while ((pos = lower.indexOf(qLower, idx)) !== -1) {
        if (pos > idx) frag.appendChild(document.createTextNode(val.slice(idx, pos)));
        const mark = document.createElement('mark');
        mark.className = 'pdf-find-hit';
        mark.textContent = val.slice(pos, pos + q.length);
        frag.appendChild(mark);
        marks.push(mark);
        idx = pos + q.length;
      }
      if (idx < val.length) frag.appendChild(document.createTextNode(val.slice(idx)));
      tn.parentNode?.replaceChild(frag, tn);
    }

    if (activeIdxInPage >= 0 && marks[activeIdxInPage]) {
      marks[activeIdxInPage].classList.add('current');
    }
    return marks;
  }

  async searchAllPages(query) {
    const token = ++this.searchToken;
    const q = (query || '').trim();
    for (const slot of this.pageSlots) this._clearSlotMarks(slot);
    this.activeSearchQuery = q;
    this.activeSearchPage = 0;
    this.activeSearchMatchInPage = -1;

    if (!q || !this.pdfDoc) return [];

    const qLower = q.toLowerCase();
    const matches = [];

    for (let p = 1; p <= this.numPages; p++) {
      if (token !== this.searchToken) return null; // cancelled by newer keystroke
      let lowerText = this.pageTextCache.get(p);
      if (lowerText === undefined) {
        try {
          const page = await this.pdfDoc.getPage(p);
          if (token !== this.searchToken) return null;
          const tc = await page.getTextContent();
          lowerText = (tc.items || [])
            .map((it) => (typeof it.str === 'string' ? it.str : ''))
            .join(' ')
            .toLowerCase();
          this.pageTextCache.set(p, lowerText);
        } catch {
          lowerText = '';
        }
      }
      if (!lowerText) continue;

      let pos = 0;
      let matchIdxInPage = 0;
      while ((pos = lowerText.indexOf(qLower, pos)) !== -1) {
        matches.push({ pageNum: p, matchIdxInPage: matchIdxInPage++ });
        pos += qLower.length;
        if (matches.length >= 600) break;
      }
      if (matches.length >= 600) break;
    }

    if (token !== this.searchToken) return null;
    // Immediately highlight already-rendered pages
    for (const slot of this.pageSlots) {
      if (slot.renderedScale === this.scale) {
        this.applyPageHighlights(slot.pageNum, q, -1);
      }
    }
    return matches;
  }

  async jumpToSearchMatch(match) {
    if (!match || !this.pdfDoc) return;
    const prevPage = this.activeSearchPage;
    this.activeSearchPage = match.pageNum;
    this.activeSearchMatchInPage = match.matchIdxInPage;

    if (prevPage && prevPage !== match.pageNum) {
      this.applyPageHighlights(prevPage, this.activeSearchQuery, -1);
    }

    const slot = this.pageSlots[match.pageNum - 1];
    if (!slot) return;
    this.currentPage = match.pageNum;
    this.onPageChange(match.pageNum, this.numPages);
    slot.shell.scrollIntoView({ behavior: 'smooth', block: 'start' });

    await this.renderPage(match.pageNum);
    const marks = this.applyPageHighlights(match.pageNum, this.activeSearchQuery, match.matchIdxInPage);
    const targetMark = marks[match.matchIdxInPage] || marks[0];
    if (targetMark) {
      targetMark.classList.add('current');
      targetMark.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
  }

  /**
   * Resolves exact page number + nearest PDF outline heading for a DOM selection node.
   */
  getLocationForNode(node, formatPageFn) {
    const el = node && node.nodeType === 1 ? node : node?.parentElement;
    const shell = el?.closest('.pdf-page-shell');
    const pageNum = Number(shell?.dataset?.pageNumber) || this.currentPage || 1;
    const parts = [formatPageFn ? formatPageFn(pageNum) : `p. ${pageNum}`];

    if (this.outline.length) {
      let nearest = '';
      for (const item of this.outline) {
        if (item.pageNum <= pageNum) nearest = item.title;
        else break;
      }
      if (nearest) {
        parts.push(nearest.length > 28 ? `${nearest.slice(0, 28)}…` : nearest);
      }
    }
    return parts.join(' · ');
  }

  cleanupObservers() {
    if (this.renderObserver) {
      this.renderObserver.disconnect();
      this.renderObserver = null;
    }
    if (this.activePageObserver) {
      this.activePageObserver.disconnect();
      this.activePageObserver = null;
    }
  }

  destroy() {
    this.renderToken++;
    this.searchToken++;
    this.cleanupObservers();
    this.pageSlots = [];
    this.pageTextCache.clear();
    this.activeSearchQuery = '';
    this.activeSearchPage = 0;
    this.activeSearchMatchInPage = -1;
    this.outline = [];
    this.numPages = 0;
    this.currentPage = 1;
    if (this.pdfDoc) {
      this.pdfDoc.destroy().catch(() => {});
      this.pdfDoc = null;
    }
    if (this.host) this.host.innerHTML = '';
  }
}
