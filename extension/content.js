(() => {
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
    recipientInputKeywords: /\b(to|cc|bcc|recipients?)\b/i,
    excludedKeywords: /\b(message body|email body|subject|search|mail list|folder)\b/i,
    recipientInputSelector: [
      '[role="combobox"]',
      '[contenteditable="true"]',
      'input[type="text"]',
      'input[type="email"]',
      'input:not([type])'
    ].join(', '),
    listboxSelector: "[role=\"listbox\"]",
    suggestionItemSelector: "[role=\"option\"]",
    emailAttributeCandidates: [
          "data-email",
          "data-address",
          "aria-label",
          "title",
          "alt"
    ],
    listboxLabelHints: /\b(people|recipient|recipients|suggestion|suggestions|contact|contacts)\b/i,
    recentInteractionWindowMs: 20000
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
    return node.hasAttribute(INTERNAL_ATTR) || Boolean(node.closest(`[${INTERNAL_ATTR}="true"]`));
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
    for (const id of idsRaw.split(/\s+/)) {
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
      showToast(`Hidden ${email} from suggestions`);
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
      showToast(`Restored ${email} to suggestions`);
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
    btn.setAttribute('aria-label', `Hide ${email} from suggestions`);
    btn.title = `Hide ${email} from suggestions`;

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
    btn.setAttribute('aria-label', `Restore ${email} to suggestions`);
    btn.title = `Remove ${email} from blacklist`;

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
    const existingRemove = itemEl.querySelector(`:scope > .${CLASS_REMOVE_BTN}`);
    if (existingRemove) {
      existingRemove.remove();
    }
    const existingRestore = itemEl.querySelector(`:scope > .${CLASS_RESTORE_BTN}`);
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
      const existingRemove = itemEl.querySelector(`:scope > .${CLASS_REMOVE_BTN}`);
      if (existingRemove) {
        existingRemove.remove();
      }

      if (!isRevealed) {
        itemEl.classList.add(CLASS_HIDDEN);
        itemEl.classList.remove(CLASS_REVEALED, CLASS_HOST, CLASS_HOST_REVEALED, CLASS_HOST_REL);
        const existingRestore = itemEl.querySelector(`:scope > .${CLASS_RESTORE_BTN}`);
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

      let restoreBtn = itemEl.querySelector(`:scope > .${CLASS_RESTORE_BTN}`);
      if (!restoreBtn) {
        restoreBtn = createRestoreButton(itemEl, email);
        itemEl.appendChild(restoreBtn);
      } else if (restoreBtn.dataset.oamEmail !== email) {
        restoreBtn.dataset.oamEmail = email;
        restoreBtn.setAttribute('aria-label', `Restore ${email} to suggestions`);
        restoreBtn.title = `Remove ${email} from blacklist`;
      }
      return true;
    }

    // Normal non-blacklisted suggestion
    itemEl.classList.remove(CLASS_HIDDEN, CLASS_REVEALED, CLASS_HOST_REVEALED);
    itemEl.classList.add(CLASS_HOST);

    const existingRestore = itemEl.querySelector(`:scope > .${CLASS_RESTORE_BTN}`);
    if (existingRestore) {
      existingRestore.remove();
    }

    if (window.getComputedStyle(itemEl).position === 'static') {
      itemEl.classList.add(CLASS_HOST_REL);
    } else {
      itemEl.classList.remove(CLASS_HOST_REL);
    }

    let btn = itemEl.querySelector(`:scope > .${CLASS_REMOVE_BTN}`);
    if (!btn) {
      btn = createRemoveButton(itemEl, email);
      itemEl.appendChild(btn);
    } else if (btn.dataset.oamEmail !== email) {
      btn.dataset.oamEmail = email;
      btn.setAttribute('aria-label', `Hide ${email} from suggestions`);
      btn.title = `Hide ${email} from suggestions`;
    }
    return false;
  }

  function syncListboxHiddenBar(listbox, hiddenCount) {
    const existingBar = listbox.querySelector(`:scope > .${CLASS_HIDDEN_BAR}`);

    if (hiddenCount <= 0) {
      revealedListboxes.delete(listbox);
      if (existingBar) {
        existingBar.remove();
      }
      return;
    }

    const isRevealed = revealedListboxes.has(listbox);
    const labelText = isRevealed
      ? `Hide ${hiddenCount} hidden`
      : `Show ${hiddenCount} hidden`;

    let bar = existingBar;
    let toggleBtn = bar ? bar.querySelector(`.${CLASS_HIDDEN_TOGGLE}`) : null;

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

    debugLog(`Processing ${listboxes.length} candidate listbox(es).`);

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
