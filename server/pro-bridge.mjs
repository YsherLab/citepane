/**
 * CitePane Open-Core Server Extension Bridge (Free Edition Stub).
 *
 * In CitePane Free (MIT), this module exposes the baseline edition metadata
 * and no-op hooks. Private Pro builds override this file to register:
 *  - Offline Ed25519 license verification (${PLUGIN_DATA}/license.json)
 *  - PDF/Document region screenshot clips (MCP resource_link provider)
 *  - Local Zotero SQLite/API metadata & BibTeX enrichment
 *  - Persistent highlight & annotation storage + Obsidian/Markdown export
 */

export const EDITION_INFO = {
  edition: 'free',
  name: 'CitePane',
  version: '1.1.0',
  licensed: false,
  upgradeUrl: 'https://github.com/YsherLab/citepane#citepane-pro',
  features: {
    multiQuoteBasket: false,
    regionClip: false,
    zoteroSync: false,
    persistentHighlights: false,
    promptTemplates: false,
  },
};

export function getEditionInfo() {
  return { ...EDITION_INFO };
}

/**
 * Called by server/index.mjs during startup so Pro builds can attach
 * additional app-only tools and MCP resources cleanly without forking core.
 */
export function registerProExtensions(_server, _ctx) {
  // No-op in Free open-source edition
}
