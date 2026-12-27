/**
 * CitePane Open-Core Frontend Extension Hook Interface.
 *
 * Keeps the MIT open-source codebase cleanly decoupled from commercial Pro modules.
 * Pro builds supply their own hooks (multi-quote basket, PDF region clip tool,
 * Zotero metadata badges, persistent highlights, and license status) via registerProHooks().
 */

const defaultEdition = {
  edition: 'free',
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

let editionState = { ...defaultEdition };
let registeredHooks = {};

export function updateEditionState(info) {
  if (!info || typeof info !== 'object') return;
  editionState = {
    ...defaultEdition,
    ...info,
    features: {
      ...defaultEdition.features,
      ...(info.features || {}),
    },
  };
}

export function getEdition() {
  return editionState;
}

export function hasProFeature(featureName) {
  return Boolean(editionState.edition === 'pro' && editionState.licensed && editionState.features?.[featureName]);
}

export function registerProHooks(hooks) {
  registeredHooks = { ...registeredHooks, ...(hooks || {}) };
}

export function getProHook(name) {
  return typeof registeredHooks[name] === 'function' ? registeredHooks[name] : null;
}
