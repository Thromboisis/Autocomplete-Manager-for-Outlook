import pkg from '../../package.json';
import { DEFAULT_ADAPTER_CONFIG, type OutlookAdapterConfig } from '../utils/blacklist';

export interface ExtensionFileSpec {
  filename: string;
  language: 'json' | 'javascript' | 'css' | 'html';
  role: string;
  content: string;
}

function escapeRegexLiteral(pattern: string, fallback: string): string {
  const trimmed = pattern.trim();
  if (!trimmed) {
    return fallback;
  }
  try {
    // Validate regex before emitting into content.js
    new RegExp(trimmed, 'i');
    return trimmed.replace(/\\/g, '\\').replace(/\//g, '\\/');
  } catch {
    return fallback;
  }
}

export function generateExtensionFiles(
  config: OutlookAdapterConfig = DEFAULT_ADAPTER_CONFIG,
  version: string = pkg.version
): ExtensionFileSpec[] {
  const matches = [
    'https://outlook.office.com/*',
    'https://outlook.office365.com/*',
  ];
  if (config.includeCloudMicrosoft) {
    matches.push('https://outlook.cloud.microsoft/*');
  }

  const iconPaths = {
    '16': 'icons/icon-16.png',
    '32': 'icons/icon-32.png',
    '48': 'icons/icon-48.png',
    '128': 'icons/icon-128.png',
  };

  const manifestJson = JSON.stringify(
    {
      manifest_version: 3,
      name: 'Autocomplete Manager for Outlook',
      version,
      description:
        'Locally hide and manage unwanted email addresses in Outlook on the web recipient autocomplete suggestions.',
      icons: iconPaths,
      permissions: ['storage'],
      action: {
        default_popup: 'popup.html',
        default_title: 'Autocomplete Manager for Outlook',
        default_icon: iconPaths,
      },
      content_scripts: [
        {
          matches,
          js: ['shared.js', 'content.js'],
          css: ['content.css'],
          run_at: 'document_idle',
        },
      ],
    },
    null,
    2
  );

  const sharedJs = `(() => {
  'use strict';

  const STORAGE_KEYS = {
    BLACKLIST: 'blacklist',
    DEBUG_MODE: 'debugMode'
  };

  const STRICT_EMAIL_REGEX = /^[a-z0-9.!#$%&'*+/=?^_\`{|}~-]+@[a-z0-9-]+(?:\\.[a-z0-9-]+)+$/i;
  const EXTRACT_EMAIL_REGEX = /[a-z0-9.!#$%&'*+/=?^_\`{|}~-]+@[a-z0-9-]+(?:\\.[a-z0-9-]+)+/gi;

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
`;

  const safeRecipientPattern = escapeRegexLiteral(
    config.recipientInputKeywords,
    DEFAULT_ADAPTER_CONFIG.recipientInputKeywords
  );
  const safeExcludedPattern = escapeRegexLiteral(
    config.excludedKeywords,
    DEFAULT_ADAPTER_CONFIG.excludedKeywords
  );
  const safeListboxSelector = config.listboxSelector.trim() || '[role="listbox"]';
  const safeItemSelector = config.suggestionItemSelector.trim() || '[role="option"]';
  const safeAttrs =
    config.emailAttributeCandidates.length > 0
      ? config.emailAttributeCandidates
      : DEFAULT_ADAPTER_CONFIG.emailAttributeCandidates;

  const contentJs = `(() => {
  'use strict';

  const Shared = globalThis.OAMShared;
  if (!Shared) {
    return;
  }

  /**
   * OUTLOOK_ADAPTER
   * ---------------------------------------------------------------------------
   * Semantic ARIA / Fluent UI heuristics. Because Outlook on the web updates its
   * DOM across tenants, these selectors are isolated here for fast tuning after
   * inspecting your live Outlook autocomplete dropdown in DevTools.
   */
  const OUTLOOK_ADAPTER = {
    recipientInputKeywords: /${safeRecipientPattern}/i,
    excludedKeywords: /${safeExcludedPattern}/i,
    recipientInputSelector: [
      '[role="combobox"]',
      '[contenteditable="true"]',
      'input[type="text"]',
      'input[type="email"]',
      'input:not([type])'
    ].join(', '),
    listboxSelector: ${JSON.stringify(safeListboxSelector)},
    suggestionItemSelector: ${JSON.stringify(safeItemSelector)},
    emailAttributeCandidates: ${JSON.stringify(safeAttrs, null, 6).replace(/\n/g, '\n    ')},
    listboxLabelHints: /\\b(people|recipient|recipients|suggestion|suggestions|contact|contacts)\\b/i,
    recentInteractionWindowMs: ${Number(config.recentInteractionWindowMs) || 20000}
  };

  const INTERNAL_ATTR = 'data-oam-internal';
  const CLASS_HIDDEN = 'oam-hidden';
  const CLASS_REVEALED = 'oam-revealed';
  const CLASS_HOST = 'oam-item-host';
  const CLASS_HOST_REVEALED = 'oam-item-host-revealed';
  const CLASS_HOST_REL = 'oam-needs-relative';
  const CLASS_REMOVE_BTN = 'oam-remove-btn';
  const CLASS_RESTORE_BTN = 'oam-restore-btn';
  const CLASS_HIDDEN_BAR = 'oam-hidden-bar';
  const CLASS_HIDDEN_TOGGLE = 'oam-hidden-toggle';
  const CLASS_TOAST = 'oam-toast';

  let blacklistSet = new Set();
  let debugMode = false;
  let lastRecipientInput = null;
  let lastRecipientInteractionAt = 0;
  let rafScheduled = false;
  let toastTimer = null;
  let toastEl = null;

  const observedListboxes = new Map();
  const revealedListboxes = new Set();

  function debugLog(...args) {
    if (debugMode) {
      console.info('[OAM Debug]', ...args);
    }
  }

  function isInternalNode(node) {
    if (!node || node.nodeType !== Node.ELEMENT_NODE) {
      return false;
    }
    return node.hasAttribute(INTERNAL_ATTR) || Boolean(node.closest(\`[\${INTERNAL_ATTR}="true"]\`));
  }

  function isElementVisible(el) {
    if (!el || !el.isConnected) {
      return false;
    }
    const style = window.getComputedStyle(el);
    if (style.display === 'none' || style.visibility === 'hidden' || style.opacity === '0') {
      return false;
    }
    return el.getClientRects().length > 0;
  }

  function getDescriptorText(el) {
    if (!el || nodeTypeSafe(el) !== Node.ELEMENT_NODE) {
      return '';
    }
    return [
      el.getAttribute('aria-label'),
      el.getAttribute('placeholder'),
      el.getAttribute('name'),
      el.getAttribute('data-testid'),
      el.getAttribute('title')
    ]
      .filter(Boolean)
      .join(' ');
  }

  function nodeTypeSafe(el) {
    return el ? el.nodeType : 0;
  }

  function findRecipientInputContext(target) {
    if (!target || target.nodeType !== Node.ELEMENT_NODE) {
      return null;
    }
    if (isInternalNode(target)) {
      return null;
    }

    const inputEl = target.matches(OUTLOOK_ADAPTER.recipientInputSelector)
      ? target
      : target.closest(OUTLOOK_ADAPTER.recipientInputSelector);

    if (!inputEl) {
      return null;
    }

    let cursor = inputEl;
    let matchedRecipient = false;

    for (let depth = 0; depth < 5 && cursor && cursor !== document.body; depth += 1) {
      const descriptor = getDescriptorText(cursor);
      if (descriptor && OUTLOOK_ADAPTER.excludedKeywords.test(descriptor)) {
        return null;
      }
      if (descriptor && OUTLOOK_ADAPTER.recipientInputKeywords.test(descriptor)) {
        matchedRecipient = true;
      }
      cursor = cursor.parentElement;
    }

    if (!matchedRecipient && inputEl.getAttribute('role') === 'combobox') {
      const controls = inputEl.getAttribute('aria-controls') || inputEl.getAttribute('aria-owns');
      if (controls) {
        matchedRecipient = true;
      }
    }

    return matchedRecipient ? inputEl : null;
  }

  function recordInteraction(event) {
    const recipientInput = findRecipientInputContext(event.target);
    if (recipientInput) {
      lastRecipientInput = recipientInput;
      lastRecipientInteractionAt = Date.now();
      debugLog('Recipient field interaction:', getDescriptorText(recipientInput) || recipientInput.tagName);
      scheduleProcess();
    }
  }

  function getReferencedListboxes(inputEl) {
    if (!inputEl || !inputEl.isConnected) {
      return [];
    }
    const idsRaw = [
      inputEl.getAttribute('aria-controls'),
      inputEl.getAttribute('aria-owns')
    ]
      .filter(Boolean)
      .join(' ');

    if (!idsRaw) {
      return [];
    }

    const results = [];
    for (const id of idsRaw.split(/\\s+/)) {
      if (!id) continue;
      const node = document.getElementById(id);
      if (node && isElementVisible(node)) {
        results.push(node);
      }
    }
    return results;
  }

  function findCandidateListboxes() {
    const candidates = new Set();
    const recentlyInteracted =
      Date.now() - lastRecipientInteractionAt <= OUTLOOK_ADAPTER.recentInteractionWindowMs;

    if (lastRecipientInput) {
      for (const lb of getReferencedListboxes(lastRecipientInput)) {
        candidates.add(lb);
      }
    }

    let allListboxes = [];
    try {
      allListboxes = Array.from(document.querySelectorAll(OUTLOOK_ADAPTER.listboxSelector));
    } catch {
      return Array.from(candidates);
    }

    for (const lb of allListboxes) {
      if (isInternalNode(lb) || !isElementVisible(lb)) {
        continue;
      }
      if (lb.getAttribute('aria-hidden') === 'true') {
        continue;
      }

      const label = getDescriptorText(lb);
      if (label && OUTLOOK_ADAPTER.excludedKeywords.test(label)) {
        continue;
      }

      const hasRecipientHint = Boolean(label && OUTLOOK_ADAPTER.listboxLabelHints.test(label));
      if (recentlyInteracted || hasRecipientHint) {
        candidates.add(lb);
      }
    }

    return Array.from(candidates);
  }

  function collectSafeText(rootEl) {
    const parts = [];
    const walker = document.createTreeWalker(rootEl, NodeFilter.SHOW_TEXT, {
      acceptNode(node) {
        const parent = node.parentElement;
        if (!parent || isInternalNode(parent)) {
          return NodeFilter.FILTER_REJECT;
        }
        return NodeFilter.FILTER_ACCEPT;
      }
    });

    let current = walker.nextNode();
    while (current) {
      if (current.nodeValue) {
        parts.push(current.nodeValue);
      }
      current = walker.nextNode();
    }
    return parts.join(' ');
  }

  function extractSingleSuggestionEmail(itemEl) {
    if (!itemEl || isInternalNode(itemEl)) {
      return null;
    }

    const foundEmails = new Set();
    const attrNodes = [itemEl, ...itemEl.querySelectorAll('*')];

    for (const node of attrNodes) {
      if (isInternalNode(node)) {
        continue;
      }
      for (const attr of OUTLOOK_ADAPTER.emailAttributeCandidates) {
        const val = node.getAttribute(attr);
        if (val) {
          for (const email of Shared.extractUniqueEmails(val)) {
            foundEmails.add(email);
          }
        }
      }
    }

    const safeText = collectSafeText(itemEl);
    for (const email of Shared.extractUniqueEmails(safeText)) {
      foundEmails.add(email);
    }

    if (foundEmails.size === 1) {
      return Array.from(foundEmails)[0];
    }

    if (foundEmails.size > 1) {
      debugLog('Skipped ambiguous item with multiple emails:', Array.from(foundEmails), itemEl);
    } else {
      debugLog('No identifiable email exposed in suggestion item:', safeText.trim(), itemEl);
    }

    return null;
  }

  function showToast(message) {
    if (!document.body) {
      return;
    }
    if (!toastEl || !toastEl.isConnected) {
      toastEl = document.createElement('div');
      toastEl.className = CLASS_TOAST;
      toastEl.setAttribute(INTERNAL_ATTR, 'true');
      toastEl.setAttribute('role', 'status');
      toastEl.setAttribute('aria-live', 'polite');
      document.body.appendChild(toastEl);
    }

    toastEl.textContent = message;
    toastEl.classList.add('oam-toast-visible');

    if (toastTimer) {
      clearTimeout(toastTimer);
    }
    toastTimer = setTimeout(() => {
      if (toastEl) {
        toastEl.classList.remove('oam-toast-visible');
      }
    }, 2600);
  }

  function blockPointerAndClick(event) {
    event.preventDefault();
    event.stopPropagation();
    if (typeof event.stopImmediatePropagation === 'function') {
      event.stopImmediatePropagation();
    }
  }

  async function handleRemoveButtonClick(event, buttonEl, itemEl) {
    blockPointerAndClick(event);

    const email = buttonEl.dataset.oamEmail;
    if (!email) {
      return;
    }

    blacklistSet.add(email);
    itemEl.classList.add(CLASS_HIDDEN);
    debugLog('Blacklisted and hid suggestion:', email);
    scheduleProcess();

    try {
      await Shared.addToBlacklist(email);
      showToast(\`Hidden \${email} from suggestions\`);
    } catch (err) {
      console.error('[Autocomplete Manager for Outlook] Failed to save blacklist entry:', err);
      showToast('Could not save address to local blacklist.');
    }
  }

  async function handleRestoreButtonClick(event, buttonEl, itemEl) {
    blockPointerAndClick(event);

    const email = buttonEl.dataset.oamEmail;
    if (!email) {
      return;
    }

    blacklistSet.delete(email);
    itemEl.classList.remove(CLASS_HIDDEN, CLASS_REVEALED, CLASS_HOST_REVEALED);
    debugLog('Restored suggestion from blacklist:', email);
    scheduleProcess();

    try {
      await Shared.removeFromBlacklist(email);
      showToast(\`Restored \${email} to suggestions\`);
    } catch (err) {
      console.error('[Autocomplete Manager for Outlook] Failed to remove blacklist entry:', err);
      showToast('Could not update local blacklist.');
    }
  }

  function createRemoveButton(itemEl, email) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = CLASS_REMOVE_BTN;
    btn.tabIndex = -1;
    btn.textContent = '×';
    btn.setAttribute(INTERNAL_ATTR, 'true');
    btn.dataset.oamEmail = email;
    btn.setAttribute('aria-label', \`Hide \${email} from suggestions\`);
    btn.title = \`Hide \${email} from suggestions\`;

    btn.addEventListener('pointerdown', blockPointerAndClick, true);
    btn.addEventListener('mousedown', blockPointerAndClick, true);
    btn.addEventListener('mouseup', blockPointerAndClick, true);
    btn.addEventListener('click', (e) => handleRemoveButtonClick(e, btn, itemEl), true);

    return btn;
  }

  function createRestoreButton(itemEl, email) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = CLASS_RESTORE_BTN;
    btn.tabIndex = -1;
    btn.textContent = 'Restore';
    btn.setAttribute(INTERNAL_ATTR, 'true');
    btn.dataset.oamEmail = email;
    btn.setAttribute('aria-label', \`Restore \${email} to suggestions\`);
    btn.title = \`Remove \${email} from blacklist\`;

    btn.addEventListener('pointerdown', blockPointerAndClick, true);
    btn.addEventListener('mousedown', blockPointerAndClick, true);
    btn.addEventListener('mouseup', blockPointerAndClick, true);
    btn.addEventListener('click', (e) => handleRestoreButtonClick(e, btn, itemEl), true);

    return btn;
  }

  function resetSuggestionItem(itemEl) {
    itemEl.classList.remove(
      CLASS_HIDDEN,
      CLASS_REVEALED,
      CLASS_HOST,
      CLASS_HOST_REVEALED,
      CLASS_HOST_REL
    );
    delete itemEl.dataset.oamEmail;
    const existingRemove = itemEl.querySelector(\`:scope > .\${CLASS_REMOVE_BTN}\`);
    if (existingRemove) {
      existingRemove.remove();
    }
    const existingRestore = itemEl.querySelector(\`:scope > .\${CLASS_RESTORE_BTN}\`);
    if (existingRestore) {
      existingRestore.remove();
    }
  }

  function syncSuggestionItem(itemEl, isRevealed) {
    if (!itemEl || !itemEl.isConnected || isInternalNode(itemEl)) {
      return false;
    }

    const email = extractSingleSuggestionEmail(itemEl);
    if (!email) {
      resetSuggestionItem(itemEl);
      return false;
    }

    itemEl.dataset.oamEmail = email;

    if (blacklistSet.has(email)) {
      const existingRemove = itemEl.querySelector(\`:scope > .\${CLASS_REMOVE_BTN}\`);
      if (existingRemove) {
        existingRemove.remove();
      }

      if (!isRevealed) {
        itemEl.classList.add(CLASS_HIDDEN);
        itemEl.classList.remove(CLASS_REVEALED, CLASS_HOST, CLASS_HOST_REVEALED, CLASS_HOST_REL);
        const existingRestore = itemEl.querySelector(\`:scope > .\${CLASS_RESTORE_BTN}\`);
        if (existingRestore) {
          existingRestore.remove();
        }
        debugLog('Hid blacklisted suggestion:', email);
        return true;
      }

      // Temporarily revealed inside this dropdown
      itemEl.classList.remove(CLASS_HIDDEN, CLASS_HOST);
      itemEl.classList.add(CLASS_REVEALED, CLASS_HOST_REVEALED);

      if (window.getComputedStyle(itemEl).position === 'static') {
        itemEl.classList.add(CLASS_HOST_REL);
      } else {
        itemEl.classList.remove(CLASS_HOST_REL);
      }

      let restoreBtn = itemEl.querySelector(\`:scope > .\${CLASS_RESTORE_BTN}\`);
      if (!restoreBtn) {
        restoreBtn = createRestoreButton(itemEl, email);
        itemEl.appendChild(restoreBtn);
      } else if (restoreBtn.dataset.oamEmail !== email) {
        restoreBtn.dataset.oamEmail = email;
        restoreBtn.setAttribute('aria-label', \`Restore \${email} to suggestions\`);
        restoreBtn.title = \`Remove \${email} from blacklist\`;
      }
      return true;
    }

    // Normal non-blacklisted suggestion
    itemEl.classList.remove(CLASS_HIDDEN, CLASS_REVEALED, CLASS_HOST_REVEALED);
    itemEl.classList.add(CLASS_HOST);

    const existingRestore = itemEl.querySelector(\`:scope > .\${CLASS_RESTORE_BTN}\`);
    if (existingRestore) {
      existingRestore.remove();
    }

    if (window.getComputedStyle(itemEl).position === 'static') {
      itemEl.classList.add(CLASS_HOST_REL);
    } else {
      itemEl.classList.remove(CLASS_HOST_REL);
    }

    let btn = itemEl.querySelector(\`:scope > .\${CLASS_REMOVE_BTN}\`);
    if (!btn) {
      btn = createRemoveButton(itemEl, email);
      itemEl.appendChild(btn);
    } else if (btn.dataset.oamEmail !== email) {
      btn.dataset.oamEmail = email;
      btn.setAttribute('aria-label', \`Hide \${email} from suggestions\`);
      btn.title = \`Hide \${email} from suggestions\`;
    }
    return false;
  }

  function syncListboxHiddenBar(listbox, hiddenCount) {
    const existingBar = listbox.querySelector(\`:scope > .\${CLASS_HIDDEN_BAR}\`);

    if (hiddenCount <= 0) {
      revealedListboxes.delete(listbox);
      if (existingBar) {
        existingBar.remove();
      }
      return;
    }

    const isRevealed = revealedListboxes.has(listbox);
    const labelText = isRevealed
      ? \`Hide \${hiddenCount} hidden\`
      : \`Show \${hiddenCount} hidden\`;

    let bar = existingBar;
    let toggleBtn = bar ? bar.querySelector(\`.\${CLASS_HIDDEN_TOGGLE}\`) : null;

    if (!bar || !toggleBtn) {
      if (bar) {
        bar.remove();
      }
      bar = document.createElement('div');
      bar.className = CLASS_HIDDEN_BAR;
      bar.setAttribute(INTERNAL_ATTR, 'true');

      toggleBtn = document.createElement('button');
      toggleBtn.type = 'button';
      toggleBtn.className = CLASS_HIDDEN_TOGGLE;
      toggleBtn.tabIndex = -1;
      toggleBtn.setAttribute(INTERNAL_ATTR, 'true');

      toggleBtn.addEventListener('pointerdown', blockPointerAndClick, true);
      toggleBtn.addEventListener('mousedown', blockPointerAndClick, true);
      toggleBtn.addEventListener('mouseup', blockPointerAndClick, true);
      toggleBtn.addEventListener(
        'click',
        (e) => {
          blockPointerAndClick(e);
          if (revealedListboxes.has(listbox)) {
            revealedListboxes.delete(listbox);
          } else {
            revealedListboxes.add(listbox);
          }
          scheduleProcess();
        },
        true
      );

      bar.appendChild(toggleBtn);
      listbox.appendChild(bar);
    } else if (listbox.lastElementChild !== bar) {
      listbox.appendChild(bar);
    }

    if (toggleBtn.textContent !== labelText) {
      toggleBtn.textContent = labelText;
    }
    toggleBtn.setAttribute('aria-expanded', isRevealed ? 'true' : 'false');
    toggleBtn.title = isRevealed
      ? 'Hide blacklisted suggestions again'
      : 'Temporarily show blacklisted suggestions in this dropdown';
  }

  function ensureListboxObserver(listbox) {
    if (observedListboxes.has(listbox)) {
      return;
    }

    const observer = new MutationObserver((mutations) => {
      const relevant = mutations.some((m) => !isInternalNode(m.target));
      if (relevant) {
        scheduleProcess();
      }
    });

    observer.observe(listbox, {
      childList: true,
      subtree: true,
      characterData: true,
      attributes: true,
      attributeFilter: Array.from(
        new Set([...OUTLOOK_ADAPTER.emailAttributeCandidates, 'aria-hidden'])
      )
    });

    observedListboxes.set(listbox, observer);
  }

  function cleanupDisconnectedListboxes() {
    for (const [listbox, observer] of observedListboxes.entries()) {
      if (!listbox.isConnected) {
        observer.disconnect();
        observedListboxes.delete(listbox);
        revealedListboxes.delete(listbox);
      }
    }
    for (const listbox of Array.from(revealedListboxes)) {
      if (!listbox.isConnected || !isElementVisible(listbox)) {
        revealedListboxes.delete(listbox);
      }
    }
  }

  function processActiveSuggestions() {
    rafScheduled = false;
    cleanupDisconnectedListboxes();

    const listboxes = findCandidateListboxes();
    if (listboxes.length === 0) {
      revealedListboxes.clear();
      return;
    }

    debugLog(\`Processing \${listboxes.length} candidate listbox(es).\`);

    for (const listbox of listboxes) {
      ensureListboxObserver(listbox);

      let items = [];
      try {
        items = Array.from(listbox.querySelectorAll(OUTLOOK_ADAPTER.suggestionItemSelector));
      } catch {
        continue;
      }

      if (items.length === 0 && listbox.children.length > 0) {
        debugLog('Listbox found with no matching suggestion items. Inspect DOM:', listbox);
      }

      const isRevealed = revealedListboxes.has(listbox);
      let hiddenCount = 0;

      for (const item of items) {
        if (syncSuggestionItem(item, isRevealed)) {
          hiddenCount += 1;
        }
      }

      syncListboxHiddenBar(listbox, hiddenCount);
    }
  }

  function scheduleProcess() {
    if (rafScheduled) {
      return;
    }
    rafScheduled = true;
    window.requestAnimationFrame(processActiveSuggestions);
  }

  function mutationsContainRelevantChanges(mutations) {
    for (const mutation of mutations) {
      if (isInternalNode(mutation.target)) {
        continue;
      }
      for (const node of mutation.addedNodes) {
        if (node.nodeType === Node.ELEMENT_NODE && !isInternalNode(node)) {
          return true;
        }
      }
      for (const node of mutation.removedNodes) {
        if (node.nodeType === Node.ELEMENT_NODE && !isInternalNode(node)) {
          return true;
        }
      }
    }
    return false;
  }

  async function init() {
    try {
      const state = await Shared.getState();
      blacklistSet = new Set(state.blacklist);
      debugMode = state.debugMode;
      debugLog('Initialized with', blacklistSet.size, 'blacklisted address(es).');
    } catch (err) {
      console.error('[Autocomplete Manager for Outlook] Initialization error:', err);
    }

    document.addEventListener('focusin', recordInteraction, true);
    document.addEventListener('input', recordInteraction, true);
    document.addEventListener(
      'keydown',
      (e) => {
        if (e.key === 'Escape' && revealedListboxes.size > 0) {
          revealedListboxes.clear();
          scheduleProcess();
        }
        recordInteraction(e);
      },
      true
    );

    const bodyObserver = new MutationObserver((mutations) => {
      if (mutationsContainRelevantChanges(mutations)) {
        scheduleProcess();
      }
    });

    if (document.body) {
      bodyObserver.observe(document.body, {
        childList: true,
        subtree: true
      });
    }

    chrome.storage.onChanged.addListener((changes, areaName) => {
      if (areaName !== 'local') {
        return;
      }
      if (changes[Shared.STORAGE_KEYS.BLACKLIST]) {
        const updated = Shared.normalizeList(changes[Shared.STORAGE_KEYS.BLACKLIST].newValue);
        blacklistSet = new Set(updated);
        debugLog('Blacklist updated from storage. Count:', blacklistSet.size);
        scheduleProcess();
      }
      if (changes[Shared.STORAGE_KEYS.DEBUG_MODE]) {
        debugMode = Boolean(changes[Shared.STORAGE_KEYS.DEBUG_MODE].newValue);
        console.info('[OAM Debug] Diagnostic logging', debugMode ? 'enabled' : 'disabled');
      }
    });
  }

  init();
})();
`;

  const contentCss = `.oam-hidden {
  display: none !important;
}

.oam-item-host {
  padding-right: 36px !important;
}

.oam-item-host-revealed {
  padding-right: 78px !important;
}

.oam-needs-relative {
  position: relative !important;
}

.oam-revealed {
  opacity: 0.78;
  background-color: rgba(128, 128, 128, 0.08) !important;
}

.oam-remove-btn {
  position: absolute;
  right: 8px;
  top: 50%;
  transform: translateY(-50%);
  z-index: 2;

  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 22px;
  height: 22px;
  padding: 0;
  margin: 0;

  border: 1px solid transparent;
  border-radius: 4px;
  background: transparent;
  color: currentColor;
  opacity: 0.65;

  font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
  font-size: 16px;
  font-weight: 600;
  line-height: 1;
  cursor: pointer;
  user-select: none;
  transition: opacity 0.12s ease, background-color 0.12s ease, color 0.12s ease;
}

.oam-remove-btn:hover,
.oam-remove-btn:focus-visible {
  opacity: 1;
  background-color: rgba(196, 43, 28, 0.14);
  border-color: rgba(196, 43, 28, 0.35);
  color: #c42b1c;
  outline: none;
}

.oam-restore-btn {
  position: absolute;
  right: 8px;
  top: 50%;
  transform: translateY(-50%);
  z-index: 2;

  display: inline-flex;
  align-items: center;
  justify-content: center;
  height: 24px;
  padding: 0 8px;
  margin: 0;

  border: 1px solid rgba(128, 128, 128, 0.35);
  border-radius: 4px;
  background: transparent;
  color: currentColor;
  opacity: 0.9;

  font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
  font-size: 11px;
  font-weight: 600;
  line-height: 1;
  cursor: pointer;
  user-select: none;
  white-space: nowrap;
  transition: opacity 0.12s ease, background-color 0.12s ease, border-color 0.12s ease, color 0.12s ease;
}

.oam-restore-btn:hover,
.oam-restore-btn:focus-visible {
  opacity: 1;
  background-color: rgba(15, 108, 189, 0.14);
  border-color: rgba(15, 108, 189, 0.45);
  color: #0f6cbd;
  outline: none;
}

.oam-hidden-bar {
  display: flex;
  align-items: center;
  justify-content: flex-end;
  padding: 6px 10px;
  border-top: 1px solid rgba(128, 128, 128, 0.22);
  font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
}

.oam-hidden-toggle {
  display: inline-flex;
  align-items: center;
  padding: 3px 8px;
  border: 1px solid rgba(128, 128, 128, 0.3);
  border-radius: 4px;
  background: transparent;
  color: currentColor;
  opacity: 0.85;
  font-family: inherit;
  font-size: 11.5px;
  font-weight: 600;
  line-height: 1.3;
  cursor: pointer;
  user-select: none;
  transition: opacity 0.12s ease, background-color 0.12s ease, border-color 0.12s ease;
}

.oam-hidden-toggle:hover,
.oam-hidden-toggle:focus-visible {
  opacity: 1;
  background-color: rgba(128, 128, 128, 0.14);
  border-color: rgba(128, 128, 128, 0.5);
  outline: none;
}

@media (prefers-color-scheme: dark) {
  .oam-remove-btn:hover,
  .oam-remove-btn:focus-visible {
    background-color: rgba(255, 119, 107, 0.18);
    border-color: rgba(255, 119, 107, 0.45);
    color: #ff8a80;
  }

  .oam-restore-btn:hover,
  .oam-restore-btn:focus-visible {
    background-color: rgba(71, 158, 245, 0.2);
    border-color: rgba(71, 158, 245, 0.5);
    color: #7ec0ff;
  }
}

.oam-toast {
  position: fixed;
  right: 20px;
  bottom: 20px;
  z-index: 2147483647;
  max-width: 340px;
  padding: 10px 14px;
  border-radius: 6px;
  font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
  font-size: 13px;
  line-height: 1.35;
  box-shadow: 0 6px 20px rgba(0, 0, 0, 0.22);

  background-color: #242424;
  color: #ffffff;
  border: 1px solid rgba(255, 255, 255, 0.12);

  opacity: 0;
  pointer-events: none;
  transform: translateY(8px);
  transition: opacity 0.16s ease, transform 0.16s ease;
}

.oam-toast.oam-toast-visible {
  opacity: 1;
  transform: translateY(0);
}

@media (prefers-color-scheme: dark) {
  .oam-toast {
    background-color: #323130;
    color: #f3f2f1;
    border-color: rgba(255, 255, 255, 0.18);
  }
}
`;

  const popupHtml = `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Autocomplete Manager for Outlook</title>
  <link rel="stylesheet" href="popup.css">
</head>
<body>
  <div class="container">
    <header class="header">
      <div class="title-row">
        <h1>Autocomplete Manager</h1>
        <span id="count-badge" class="count-label">0 hidden</span>
      </div>
      <p class="subtitle">Blocked addresses are hidden from Outlook To, Cc, and Bcc suggestions.</p>
    </header>

    <form id="add-form" class="add-form" novalidate>
      <label for="add-input" class="sr-only">Add email address to blacklist</label>
      <input
        id="add-input"
        type="email"
        placeholder="Add email (e.g. old@example.com)"
        autocomplete="off"
        spellcheck="false"
        required
      >
      <button type="submit" class="btn btn-primary">Add</button>
    </form>

    <div id="status-message" class="status-message" role="status" aria-live="polite"></div>

    <div class="search-row">
      <label for="search-input" class="sr-only">Search blacklisted addresses</label>
      <input
        id="search-input"
        type="search"
        placeholder="Search blocked addresses..."
        autocomplete="off"
        spellcheck="false"
      >
    </div>

    <main class="list-wrapper">
      <ul id="blacklist-ul" class="blacklist-ul" aria-label="Blacklisted email addresses"></ul>
      <div id="empty-state" class="empty-state" hidden></div>
    </main>

    <section id="clear-confirm-bar" class="confirm-bar" hidden>
      <span id="clear-confirm-text">Remove all blocked addresses?</span>
      <div class="confirm-actions">
        <button id="confirm-clear-btn" type="button" class="btn btn-danger btn-sm">Confirm</button>
        <button id="cancel-clear-btn" type="button" class="btn btn-secondary btn-sm">Cancel</button>
      </div>
    </section>

    <footer class="footer">
      <div class="footer-actions">
        <button id="import-btn" type="button" class="btn btn-secondary btn-sm">Import JSON</button>
        <button id="export-btn" type="button" class="btn btn-secondary btn-sm">Export JSON</button>
        <button id="clear-btn" type="button" class="btn btn-danger-outline btn-sm">Clear All</button>
        <input id="import-file-input" type="file" accept=".json,application/json" hidden>
      </div>

      <div class="footer-meta">
        <label class="debug-toggle">
          <input id="debug-checkbox" type="checkbox">
          <span>Diagnostic logging</span>
        </label>
        <span class="privacy-note">Stored locally only</span>
      </div>
    </footer>
  </div>

  <script src="shared.js"></script>
  <script src="popup.js"></script>
</body>
</html>
`;

  const popupCss = `:root {
  --bg: #ffffff;
  --surface: #f5f5f5;
  --surface-hover: #ebebeb;
  --border: #dcdcdc;
  --text: #1f1f1f;
  --text-muted: #616161;
  --primary: #0f6cbd;
  --primary-hover: #115ea3;
  --danger: #c42b1c;
  --danger-hover: #a4262c;
  --danger-soft: rgba(196, 43, 28, 0.1);
  --success: #107c10;
}

@media (prefers-color-scheme: dark) {
  :root {
    --bg: #1f1f1f;
    --surface: #2b2b2b;
    --surface-hover: #363636;
    --border: #3d3d3d;
    --text: #f3f3f3;
    --text-muted: #b3b3b3;
    --primary: #479ef5;
    --primary-hover: #62abf5;
    --danger: #f1707b;
    --danger-hover: #f48791;
    --danger-soft: rgba(241, 112, 123, 0.16);
    --success: #6ccb5f;
  }
}

* {
  box-sizing: border-box;
}

body {
  margin: 0;
  width: 360px;
  background-color: var(--bg);
  color: var(--text);
  font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
  font-size: 13px;
  line-height: 1.4;
}

.sr-only {
  position: absolute;
  width: 1px;
  height: 1px;
  overflow: hidden;
  clip: rect(0, 0, 0, 0);
  white-space: nowrap;
}

.container {
  display: flex;
  flex-direction: column;
  padding: 14px;
  gap: 10px;
}

.header h1 {
  margin: 0;
  font-size: 15px;
  font-weight: 600;
}

.title-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
}

.count-label {
  color: var(--primary);
  font-size: 12px;
  font-weight: 600;
  font-variant-numeric: tabular-nums;
}

.subtitle {
  margin: 4px 0 0;
  color: var(--text-muted);
  font-size: 12px;
}

.add-form {
  display: flex;
  gap: 6px;
}

input[type="email"],
input[type="search"] {
  width: 100%;
  padding: 7px 9px;
  border: 1px solid var(--border);
  border-radius: 5px;
  background-color: var(--bg);
  color: var(--text);
  font-size: 13px;
}

input[type="email"]:focus,
input[type="search"]:focus {
  outline: 2px solid var(--primary);
  outline-offset: -1px;
}

.btn {
  padding: 7px 12px;
  border: 1px solid transparent;
  border-radius: 5px;
  font-size: 12px;
  font-weight: 600;
  cursor: pointer;
  white-space: nowrap;
}

.btn:disabled {
  opacity: 0.45;
  cursor: not-allowed;
}

.btn-sm {
  padding: 5px 9px;
}

.btn-primary {
  background-color: var(--primary);
  color: #ffffff;
}

.btn-primary:hover:not(:disabled) {
  background-color: var(--primary-hover);
}

.btn-secondary {
  background-color: var(--surface);
  color: var(--text);
  border-color: var(--border);
}

.btn-secondary:hover:not(:disabled) {
  background-color: var(--surface-hover);
}

.btn-danger {
  background-color: var(--danger);
  color: #ffffff;
}

.btn-danger:hover:not(:disabled) {
  background-color: var(--danger-hover);
}

.btn-danger-outline {
  background-color: transparent;
  color: var(--danger);
  border-color: var(--border);
}

.btn-danger-outline:hover:not(:disabled) {
  background-color: var(--danger-soft);
  border-color: var(--danger);
}

.status-message {
  min-height: 16px;
  font-size: 12px;
  color: var(--text-muted);
}

.status-message.is-error {
  color: var(--danger);
}

.status-message.is-success {
  color: var(--success);
}

.list-wrapper {
  border: 1px solid var(--border);
  border-radius: 6px;
  background-color: var(--surface);
  height: 210px;
  overflow-y: auto;
}

.blacklist-ul {
  list-style: none;
  margin: 0;
  padding: 0;
}

.blacklist-item {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  padding: 7px 10px;
  border-bottom: 1px solid var(--border);
}

.blacklist-item:last-child {
  border-bottom: none;
}

.blacklist-email {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  font-size: 12.5px;
}

.item-remove-btn {
  flex-shrink: 0;
  padding: 2px 7px;
  border: 1px solid transparent;
  border-radius: 4px;
  background: transparent;
  color: var(--text-muted);
  font-size: 14px;
  font-weight: 600;
  cursor: pointer;
}

.item-remove-btn:hover {
  background-color: var(--danger-soft);
  color: var(--danger);
}

.empty-state {
  padding: 28px 14px;
  text-align: center;
  color: var(--text-muted);
  font-size: 12px;
}

.confirm-bar {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  padding: 8px 10px;
  border-radius: 6px;
  background-color: var(--danger-soft);
  border: 1px solid var(--danger);
  font-size: 12px;
}

.confirm-bar[hidden] {
  display: none;
}

.confirm-actions {
  display: flex;
  gap: 6px;
}

.footer {
  display: flex;
  flex-direction: column;
  gap: 8px;
  padding-top: 4px;
  border-top: 1px solid var(--border);
}

.footer-actions {
  display: flex;
  justify-content: space-between;
  gap: 6px;
}

.footer-meta {
  display: flex;
  align-items: center;
  justify-content: space-between;
  font-size: 11px;
  color: var(--text-muted);
}

.debug-toggle {
  display: inline-flex;
  align-items: center;
  gap: 5px;
  cursor: pointer;
}
`;

  const popupJs = `(() => {
  'use strict';

  const Shared = globalThis.OAMShared;

  const elements = {
    countBadge: document.getElementById('count-badge'),
    addForm: document.getElementById('add-form'),
    addInput: document.getElementById('add-input'),
    statusMessage: document.getElementById('status-message'),
    searchInput: document.getElementById('search-input'),
    blacklistUl: document.getElementById('blacklist-ul'),
    emptyState: document.getElementById('empty-state'),
    clearConfirmBar: document.getElementById('clear-confirm-bar'),
    clearConfirmText: document.getElementById('clear-confirm-text'),
    confirmClearBtn: document.getElementById('confirm-clear-btn'),
    cancelClearBtn: document.getElementById('cancel-clear-btn'),
    importBtn: document.getElementById('import-btn'),
    exportBtn: document.getElementById('export-btn'),
    clearBtn: document.getElementById('clear-btn'),
    importFileInput: document.getElementById('import-file-input'),
    debugCheckbox: document.getElementById('debug-checkbox')
  };

  let currentBlacklist = [];
  let statusTimeout = null;

  function setStatus(text, type = 'info') {
    elements.statusMessage.textContent = text;
    elements.statusMessage.classList.remove('is-error', 'is-success');
    if (type === 'error') {
      elements.statusMessage.classList.add('is-error');
    } else if (type === 'success') {
      elements.statusMessage.classList.add('is-success');
    }

    if (statusTimeout) {
      clearTimeout(statusTimeout);
    }
    if (text) {
      statusTimeout = setTimeout(() => {
        elements.statusMessage.textContent = '';
        elements.statusMessage.classList.remove('is-error', 'is-success');
      }, 4000);
    }
  }

  function render() {
    const query = elements.searchInput.value.trim().toLowerCase();
    const filtered = query
      ? currentBlacklist.filter((email) => email.includes(query))
      : currentBlacklist;

    elements.countBadge.textContent = \`\${currentBlacklist.length} hidden\`;
    elements.exportBtn.disabled = currentBlacklist.length === 0;
    elements.clearBtn.disabled = currentBlacklist.length === 0;

    elements.blacklistUl.textContent = '';

    if (currentBlacklist.length === 0) {
      elements.emptyState.hidden = false;
      elements.emptyState.textContent =
        'No blacklisted addresses yet. Add one above or click × beside an Outlook suggestion.';
      return;
    }

    if (filtered.length === 0) {
      elements.emptyState.hidden = false;
      elements.emptyState.textContent = \`No addresses match "\${query}".\`;
      return;
    }

    elements.emptyState.hidden = true;

    const fragment = document.createDocumentFragment();
    for (const email of filtered) {
      const li = document.createElement('li');
      li.className = 'blacklist-item';

      const span = document.createElement('span');
      span.className = 'blacklist-email';
      span.textContent = email;
      span.title = email;

      const removeBtn = document.createElement('button');
      removeBtn.type = 'button';
      removeBtn.className = 'item-remove-btn';
      removeBtn.textContent = '×';
      removeBtn.setAttribute('aria-label', \`Remove \${email} from blacklist\`);
      removeBtn.title = \`Remove \${email}\`;
      removeBtn.addEventListener('click', () => handleRemoveOne(email));

      li.appendChild(span);
      li.appendChild(removeBtn);
      fragment.appendChild(li);
    }

    elements.blacklistUl.appendChild(fragment);
  }

  async function refreshState() {
    const state = await Shared.getState();
    currentBlacklist = state.blacklist;
    elements.debugCheckbox.checked = state.debugMode;
    render();
  }

  async function handleAddSubmit(event) {
    event.preventDefault();
    const raw = elements.addInput.value;
    const normalized = Shared.normalizeEmail(raw);

    if (!normalized) {
      setStatus('Please enter a valid email address.', 'error');
      elements.addInput.focus();
      return;
    }

    try {
      const result = await Shared.addToBlacklist(normalized);
      currentBlacklist = result.blacklist;
      elements.addInput.value = '';
      render();
      if (result.added) {
        setStatus(\`Added \${normalized}.\`, 'success');
      } else {
        setStatus(\`\${normalized} is already in the blacklist.\`, 'info');
      }
    } catch (err) {
      setStatus(\`Failed to add address: \${err.message}\`, 'error');
    }
  }

  async function handleRemoveOne(email) {
    try {
      const result = await Shared.removeFromBlacklist(email);
      currentBlacklist = result.blacklist;
      render();
      setStatus(\`Removed \${email}.\`, 'success');
    } catch (err) {
      setStatus(\`Failed to remove address: \${err.message}\`, 'error');
    }
  }

  function openClearConfirmation() {
    if (currentBlacklist.length === 0) {
      return;
    }
    elements.clearConfirmText.textContent = \`Remove all \${currentBlacklist.length} blocked address(es)?\`;
    elements.clearConfirmBar.hidden = false;
  }

  function closeClearConfirmation() {
    elements.clearConfirmBar.hidden = true;
  }

  async function handleConfirmClear() {
    try {
      currentBlacklist = await Shared.saveBlacklist([]);
      closeClearConfirmation();
      render();
      setStatus('Blacklist cleared.', 'success');
    } catch (err) {
      setStatus(\`Failed to clear blacklist: \${err.message}\`, 'error');
    }
  }

  function handleExportJson() {
    const payload = {
      name: 'Autocomplete Manager for Outlook Blacklist',
      version: 1,
      exportedAt: new Date().toISOString(),
      blacklist: currentBlacklist
    };

    const blob = new Blob([JSON.stringify(payload, null, 2)], {
      type: 'application/json'
    });
    const url = URL.createObjectURL(blob);
    const dateStamp = new Date().toISOString().slice(0, 10);

    const a = document.createElement('a');
    a.href = url;
    a.download = \`outlook-autocomplete-blacklist-\${dateStamp}.json\`;
    document.body.appendChild(a);
    a.click();
    a.remove();

    setTimeout(() => URL.revokeObjectURL(url), 1000);
    setStatus(\`Exported \${currentBlacklist.length} address(es).\`, 'success');
  }

  async function handleImportFile(event) {
    const file = event.target.files?.[0];
    event.target.value = '';
    if (!file) {
      return;
    }

    try {
      const text = await file.text();
      const parsed = JSON.parse(text);

      let rawItems = null;
      if (Array.isArray(parsed)) {
        rawItems = parsed;
      } else if (parsed && Array.isArray(parsed.blacklist)) {
        rawItems = parsed.blacklist;
      } else {
        setStatus('Invalid JSON format. Expected an array or { "blacklist": [...] }.', 'error');
        return;
      }

      const existingSet = new Set(currentBlacklist);
      let addedCount = 0;
      let invalidCount = 0;

      for (const item of rawItems) {
        const normalized = Shared.normalizeEmail(item);
        if (!normalized) {
          invalidCount += 1;
          continue;
        }
        if (!existingSet.has(normalized)) {
          existingSet.add(normalized);
          addedCount += 1;
        }
      }

      currentBlacklist = await Shared.saveBlacklist(Array.from(existingSet));
      render();

      const skippedMsg = invalidCount > 0 ? \` (\${invalidCount} invalid ignored)\` : '';
      setStatus(\`Imported \${addedCount} new address(es)\${skippedMsg}.\`, 'success');
    } catch (err) {
      setStatus(\`Import failed: \${err.message}\`, 'error');
    }
  }

  async function handleDebugToggle() {
    try {
      await Shared.setDebugMode(elements.debugCheckbox.checked);
      setStatus(
        elements.debugCheckbox.checked ? 'Diagnostic logging enabled.' : 'Diagnostic logging disabled.',
        'info'
      );
    } catch (err) {
      setStatus(\`Could not update diagnostic setting: \${err.message}\`, 'error');
    }
  }

  function init() {
    elements.addForm.addEventListener('submit', handleAddSubmit);
    elements.searchInput.addEventListener('input', render);
    elements.clearBtn.addEventListener('click', openClearConfirmation);
    elements.confirmClearBtn.addEventListener('click', handleConfirmClear);
    elements.cancelClearBtn.addEventListener('click', closeClearConfirmation);
    elements.exportBtn.addEventListener('click', handleExportJson);
    elements.importBtn.addEventListener('click', () => elements.importFileInput.click());
    elements.importFileInput.addEventListener('change', handleImportFile);
    elements.debugCheckbox.addEventListener('change', handleDebugToggle);

    chrome.storage.onChanged.addListener((changes, areaName) => {
      if (areaName === 'local' && changes[Shared.STORAGE_KEYS.BLACKLIST]) {
        currentBlacklist = Shared.normalizeList(changes[Shared.STORAGE_KEYS.BLACKLIST].newValue);
        render();
      }
    });

    refreshState().catch((err) => {
      setStatus(\`Failed to load blacklist: \${err.message}\`, 'error');
    });
  }

  init();
})();
`;

  return [
    {
      filename: 'manifest.json',
      language: 'json',
      role: 'Manifest V3 configuration, host scopes, and minimal storage permission',
      content: manifestJson,
    },
    {
      filename: 'shared.js',
      language: 'javascript',
      role: 'Case-insensitive email normalization, extraction, and chrome.storage.local wrapper',
      content: sharedJs,
    },
    {
      filename: 'content.js',
      language: 'javascript',
      role: 'Outlook DOM observer, OUTLOOK_ADAPTER heuristics, × button injection, and filtering',
      content: contentJs,
    },
    {
      filename: 'content.css',
      language: 'css',
      role: 'Light/dark adaptive styling for injected × buttons, hidden rows, and toast notices',
      content: contentCss,
    },
    {
      filename: 'popup.html',
      language: 'html',
      role: 'Extension toolbar popup markup for managing the local blacklist',
      content: popupHtml,
    },
    {
      filename: 'popup.css',
      language: 'css',
      role: 'Popup stylesheet supporting light and dark system themes',
      content: popupCss,
    },
    {
      filename: 'popup.js',
      language: 'javascript',
      role: 'Popup search, manual add, individual removal, two-step clear, and JSON import/export',
      content: popupJs,
    },
  ];
}
