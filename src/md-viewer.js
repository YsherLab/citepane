import { marked } from 'marked';
import katex from 'katex';

marked.setOptions({
  gfm: true,
  breaks: false,
});

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function renderLatexToMathML(tex, displayMode) {
  try {
    const html = katex.renderToString(tex.trim(), {
      displayMode,
      throwOnError: false,
      strict: 'ignore',
      output: 'mathml',
    });
    return displayMode
      ? `<div class="cp-md-math-block">${html}</div>`
      : `<span class="cp-md-math-inline">${html}</span>`;
  } catch {
    return escapeHtml(displayMode ? `$$${tex}$$` : `$${tex}$`);
  }
}

/**
 * Protects fenced code blocks & inline code, converts $$...$$ and $...$ LaTeX
 * equations to native zero-webfont MathML via KaTeX, then runs Marked.
 */
function parseMarkdownWithMath(rawText) {
  const codePlaceholders = [];
  const mathPlaceholders = [];

  // 1. Protect fenced code blocks
  let src = rawText.replace(/```[\s\S]*?```|~~~[\s\S]*?~~~/g, (m) => {
    const id = codePlaceholders.length;
    codePlaceholders.push(m);
    return `@@CP_CODE_BLOCK_${id}@@`;
  });

  // 2. Protect inline code spans
  src = src.replace(/`[^`\r\n]+`/g, (m) => {
    const id = codePlaceholders.length;
    codePlaceholders.push(m);
    return `@@CP_CODE_SPAN_${id}@@`;
  });

  // 3. Display math $$...$$ (multiline supported)
  src = src.replace(/\$\$([\s\S]+?)\$\$/g, (_m, expr) => {
    const id = mathPlaceholders.length;
    mathPlaceholders.push(renderLatexToMathML(expr, true));
    return `\n\n@@CP_MATH_BLOCK_${id}@@\n\n`;
  });

  // 4. Inline math $...$ (avoid matching currency like "$100" or escaped "\$")
  src = src.replace(/(^|[^\\$])\$([^\s$](?:[^$\r\n]*?[^\s$])?)\$(?!\d)/g, (_m, prefix, expr) => {
    // Skip obvious bare prices like "$19" or "$19–$39"
    if (/^\d+(?:[.,]\d+)?$/.test(expr.trim())) return `${prefix}$${expr}$`;
    const id = mathPlaceholders.length;
    mathPlaceholders.push(renderLatexToMathML(expr, false));
    return `${prefix}@@CP_MATH_INLINE_${id}@@`;
  });

  // 5. Restore code placeholders before Marked runs so Marked renders code normally
  src = src.replace(/@@CP_CODE_(?:BLOCK|SPAN)_(\d+)@@/g, (_m, idx) => codePlaceholders[Number(idx)] || '');

  let html = marked.parse(src);

  // 6. Restore rendered MathML blocks/inlines
  html = html.replace(/<p>\s*@@CP_MATH_BLOCK_(\d+)@@\s*<\/p>/g, (_m, idx) => mathPlaceholders[Number(idx)] || '');
  html = html.replace(/@@CP_MATH_(?:BLOCK|INLINE)_(\d+)@@/g, (_m, idx) => mathPlaceholders[Number(idx)] || '');
  return html;
}

function sanitizeMarkdownHtml(html) {
  const parser = new DOMParser();
  const doc = parser.parseFromString(`<div>${html}</div>`, 'text/html');
  const root = doc.body.firstElementChild;
  if (!root) return '';

  root.querySelectorAll('script, iframe, object, embed, form').forEach((el) => el.remove());
  root.querySelectorAll('*').forEach((el) => {
    for (const attr of Array.from(el.attributes)) {
      const name = attr.name.toLowerCase();
      const val = String(attr.value || '').trim().toLowerCase();
      if (name.startsWith('on')) {
        el.removeAttribute(attr.name);
      } else if ((name === 'href' || name === 'src') && val.startsWith('javascript:')) {
        el.removeAttribute(attr.name);
      }
    }
    if (el.tagName === 'A' && el.getAttribute('href')) {
      el.setAttribute('target', '_blank');
      el.setAttribute('rel', 'noopener noreferrer');
    }
  });
  return root.innerHTML;
}

export function renderMarkdownDocument(text, { previewHost, rawHost, isPlainText = false }) {
  const content = String(text || '');
  rawHost.textContent = content;

  if (isPlainText) {
    previewHost.innerHTML = `<pre class="md-plain-pre">${escapeHtml(content)}</pre>`;
    return { headings: [], charCount: content.replace(/\s+/g, '').length };
  }

  const rawHtml = parseMarkdownWithMath(content);
  previewHost.innerHTML = sanitizeMarkdownHtml(rawHtml);

  const headings = [];
  let idx = 0;
  for (const h of previewHost.querySelectorAll('h1, h2, h3, h4')) {
    const label = (h.textContent || '').replace(/\s+/g, ' ').trim();
    if (!label) continue;
    const id = `cp-md-h-${idx++}`;
    h.id = id;
    const level = Number(h.tagName.slice(1)) || 1;
    headings.push({ id, level, text: label, element: h });
  }

  const charCount = (previewHost.textContent || '').replace(/\s+/g, '').length;
  return { headings, charCount };
}

export function getMarkdownLocationForNode(node, headings = []) {
  const el = node && node.nodeType === 1 ? node : node?.parentElement;
  if (!el || !headings.length) return '';
  let nearest = '';
  for (const h of headings) {
    if (!h?.element || !h.element.isConnected) continue;
    const pos = h.element.compareDocumentPosition(el);
    if (
      h.element === el ||
      (pos & Node.DOCUMENT_POSITION_CONTAINED_BY) !== 0 ||
      (pos & Node.DOCUMENT_POSITION_FOLLOWING) !== 0
    ) {
      nearest = h.text;
    } else {
      break;
    }
  }
  if (!nearest) return '';
  return nearest.length > 32 ? `${nearest.slice(0, 32)}…` : nearest;
}
