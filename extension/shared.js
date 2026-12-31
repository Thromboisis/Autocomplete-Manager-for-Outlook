(() => {
  'use strict';

  const STORAGE_KEYS = {
    BLACKLIST: 'blacklist',
    DEBUG_MODE: 'debugMode'
  };

  const STRICT_EMAIL_REGEX = /^[a-z0-9.!#$%&'*+/=?^_`{|}~-]+@[a-z0-9-]+(?:\.[a-z0-9-]+)+$/i;
  const EXTRACT_EMAIL_REGEX = /[a-z0-9.!#$%&'*+/=?^_`{|}~-]+@[a-z0-9-]+(?:\.[a-z0-9-]+)+/gi;

  function normalizeEmail(value) {
    if (typeof value !== 'string') {
      return null;
    }
    const trimmed = value.trim().toLowerCase();
    if (!trimmed || trimmed.length > 320) {
      return null;
    }
    return STRICT_EMAIL_REGEX.test(trimmed) ? trimmed : null;
  }

  function extractUniqueEmails(text) {
    const results = new Set();
    if (typeof text !== 'string' || !text.includes('@')) {
      return results;
    }
    const matches = text.match(EXTRACT_EMAIL_REGEX);
    if (!matches) {
      return results;
    }
    for (const raw of matches) {
      const normalized = normalizeEmail(raw);
      if (normalized) {
        results.add(normalized);
      }
    }
    return results;
  }

  function normalizeList(items) {
    const set = new Set();
    if (Array.isArray(items)) {
      for (const item of items) {
        const normalized = normalizeEmail(item);
        if (normalized) {
          set.add(normalized);
        }
      }
    }
    return Array.from(set).sort();
  }

  function getState() {
    return new Promise((resolve, reject) => {
      chrome.storage.local.get(
        {
          [STORAGE_KEYS.BLACKLIST]: [],
          [STORAGE_KEYS.DEBUG_MODE]: false
        },
        (result) => {
          if (chrome.runtime.lastError) {
            reject(new Error(chrome.runtime.lastError.message));
            return;
          }
          resolve({
            blacklist: normalizeList(result[STORAGE_KEYS.BLACKLIST]),
            debugMode: Boolean(result[STORAGE_KEYS.DEBUG_MODE])
          });
        }
      );
    });
  }

  function saveBlacklist(items) {
    const normalized = normalizeList(items);
    return new Promise((resolve, reject) => {
      chrome.storage.local.set({ [STORAGE_KEYS.BLACKLIST]: normalized }, () => {
        if (chrome.runtime.lastError) {
          reject(new Error(chrome.runtime.lastError.message));
          return;
        }
        resolve(normalized);
      });
    });
  }

  async function addToBlacklist(email) {
    const normalized = normalizeEmail(email);
    if (!normalized) {
      throw new Error('Invalid email address.');
    }
    const { blacklist } = await getState();
    if (blacklist.includes(normalized)) {
      return { blacklist, added: false, email: normalized };
    }
    const updated = await saveBlacklist([...blacklist, normalized]);
    return { blacklist: updated, added: true, email: normalized };
  }

  async function removeFromBlacklist(email) {
    const normalized = normalizeEmail(email);
    if (!normalized) {
      return { blacklist: (await getState()).blacklist, removed: false };
    }
    const { blacklist } = await getState();
    const filtered = blacklist.filter((item) => item !== normalized);
    const updated = await saveBlacklist(filtered);
    return { blacklist: updated, removed: filtered.length !== blacklist.length };
  }

  function setDebugMode(enabled) {
    return new Promise((resolve, reject) => {
      chrome.storage.local.set({ [STORAGE_KEYS.DEBUG_MODE]: Boolean(enabled) }, () => {
        if (chrome.runtime.lastError) {
          reject(new Error(chrome.runtime.lastError.message));
          return;
        }
        resolve(Boolean(enabled));
      });
    });
  }

  globalThis.OAMShared = Object.freeze({
    STORAGE_KEYS,
    normalizeEmail,
    extractUniqueEmails,
    normalizeList,
    getState,
    saveBlacklist,
    addToBlacklist,
    removeFromBlacklist,
    setDebugMode
  });
})();
