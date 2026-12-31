(() => {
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

    elements.countBadge.textContent = `${currentBlacklist.length} hidden`;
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
      elements.emptyState.textContent = `No addresses match "${query}".`;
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
      removeBtn.setAttribute('aria-label', `Remove ${email} from blacklist`);
      removeBtn.title = `Remove ${email}`;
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
        setStatus(`Added ${normalized}.`, 'success');
      } else {
        setStatus(`${normalized} is already in the blacklist.`, 'info');
      }
    } catch (err) {
      setStatus(`Failed to add address: ${err.message}`, 'error');
    }
  }

  async function handleRemoveOne(email) {
    try {
      const result = await Shared.removeFromBlacklist(email);
      currentBlacklist = result.blacklist;
      render();
      setStatus(`Removed ${email}.`, 'success');
    } catch (err) {
      setStatus(`Failed to remove address: ${err.message}`, 'error');
    }
  }

  function openClearConfirmation() {
    if (currentBlacklist.length === 0) {
      return;
    }
    elements.clearConfirmText.textContent = `Remove all ${currentBlacklist.length} blocked address(es)?`;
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
      setStatus(`Failed to clear blacklist: ${err.message}`, 'error');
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
    a.download = `outlook-autocomplete-blacklist-${dateStamp}.json`;
    document.body.appendChild(a);
    a.click();
    a.remove();

    setTimeout(() => URL.revokeObjectURL(url), 1000);
    setStatus(`Exported ${currentBlacklist.length} address(es).`, 'success');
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

      const skippedMsg = invalidCount > 0 ? ` (${invalidCount} invalid ignored)` : '';
      setStatus(`Imported ${addedCount} new address(es)${skippedMsg}.`, 'success');
    } catch (err) {
      setStatus(`Import failed: ${err.message}`, 'error');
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
      setStatus(`Could not update diagnostic setting: ${err.message}`, 'error');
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
      setStatus(`Failed to load blacklist: ${err.message}`, 'error');
    });
  }

  init();
})();
