import React, { useRef, useState } from 'react';
import { Download, Search, Trash2, Upload } from 'lucide-react';
import {
  addEmailToList,
  buildExportPayload,
  parseImportedBlacklistJson,
} from '../utils/blacklist';

interface PopupSimulatorProps {
  blacklist: string[];
  debugMode: boolean;
  onUpdateBlacklist: (next: string[]) => void;
  onToggleDebugMode: (enabled: boolean) => void;
}

export function PopupSimulator({
  blacklist,
  debugMode,
  onUpdateBlacklist,
  onToggleDebugMode,
}: PopupSimulatorProps) {
  const [addInput, setAddInput] = useState('');
  const [searchQuery, setSearchQuery] = useState('');
  const [status, setStatus] = useState<{ text: string; tone: 'info' | 'success' | 'error' } | null>(
    null
  );
  const [confirmClearOpen, setConfirmClearOpen] = useState(false);

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const statusTimerRef = useRef<number | null>(null);

  const showStatus = (text: string, tone: 'info' | 'success' | 'error' = 'info') => {
    setStatus({ text, tone });
    if (statusTimerRef.current) {
      window.clearTimeout(statusTimerRef.current);
    }
    statusTimerRef.current = window.setTimeout(() => {
      setStatus(null);
    }, 4000);
  };

  const normalizedSearch = searchQuery.trim().toLowerCase();
  const filtered = normalizedSearch
    ? blacklist.filter((email) => email.includes(normalizedSearch))
    : blacklist;

  const handleAddSubmit = (event: React.FormEvent) => {
    event.preventDefault();
    const result = addEmailToList(blacklist, addInput);
    if (result.error) {
      showStatus(result.error, 'error');
      return;
    }
    onUpdateBlacklist(result.list);
    setAddInput('');
    if (result.added && result.email) {
      showStatus(`Added ${result.email}.`, 'success');
    } else if (result.email) {
      showStatus(`${result.email} is already in the blacklist.`, 'info');
    }
  };

  const handleRemoveOne = (email: string) => {
    const next = blacklist.filter((item) => item !== email);
    onUpdateBlacklist(next);
    showStatus(`Removed ${email}.`, 'success');
  };

  const handleConfirmClear = () => {
    onUpdateBlacklist([]);
    setConfirmClearOpen(false);
    showStatus('Blacklist cleared.', 'success');
  };

  const handleExport = () => {
    const json = buildExportPayload(blacklist);
    const blob = new Blob([json], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const dateStamp = new Date().toISOString().slice(0, 10);
    const a = document.createElement('a');
    a.href = url;
    a.download = `outlook-autocomplete-blacklist-${dateStamp}.json`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
    showStatus(`Exported ${blacklist.length} address(es).`, 'success');
  };

  const handleImportChange = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    event.target.value = '';
    if (!file) {
      return;
    }
    try {
      const text = await file.text();
      const result = parseImportedBlacklistJson(text, blacklist);
      if (result.error) {
        showStatus(result.error, 'error');
        return;
      }
      onUpdateBlacklist(result.validEmails);
      const invalidPart =
        result.invalidCount > 0 ? ` (${result.invalidCount} invalid ignored)` : '';
      showStatus(`Imported ${result.addedCount} new address(es)${invalidPart}.`, 'success');
    } catch (err) {
      showStatus(
        `Import failed: ${err instanceof Error ? err.message : 'Unable to read file'}`,
        'error'
      );
    }
  };

  return (
    <aside
      aria-label="Extension popup preview"
      className="flex w-full flex-col rounded-lg border border-slate-200 bg-white p-4 shadow-sm dark:border-slate-800 dark:bg-slate-900"
    >
      {/* Popup Header */}
      <div className="flex items-baseline justify-between gap-2">
        <h2 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
          Extension Popup
        </h2>
        <span
          className="text-xs font-semibold text-[#0f6cbd] tabular-nums dark:text-[#479ef5]"
          data-testid="popup-count"
        >
          {blacklist.length} hidden
        </span>
      </div>
      <p className="mt-1 text-xs text-slate-500 dark:text-slate-400">
        Synced live with the simulator via local storage, mirroring chrome.storage.local.
      </p>

      {/* Add Address Form */}
      <form onSubmit={handleAddSubmit} noValidate className="mt-3 flex gap-2">
        <label htmlFor="popup-add-email" className="sr-only">
          Add email address to blacklist
        </label>
        <input
          id="popup-add-email"
          type="email"
          value={addInput}
          onChange={(e) => setAddInput(e.target.value)}
          placeholder="Add email (e.g. old@example.com)"
          autoComplete="off"
          spellCheck={false}
          className="min-w-0 flex-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-900 placeholder:text-slate-400 focus:border-[#0f6cbd] focus:outline-none focus:ring-2 focus:ring-[#0f6cbd]/20 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100 dark:placeholder:text-slate-500"
        />
        <button
          type="submit"
          className="rounded-md bg-[#0f6cbd] px-3 py-1.5 text-xs font-semibold text-white transition-colors hover:bg-[#115ea3] whitespace-nowrap shrink-0"
        >
          Add
        </button>
      </form>

      {/* Status Message */}
      <div
        role="status"
        aria-live="polite"
        className={`mt-2 min-h-[16px] text-xs ${
          status?.tone === 'error'
            ? 'text-[#c42b1c] dark:text-[#f1707b]'
            : status?.tone === 'success'
              ? 'text-emerald-700 dark:text-emerald-400'
              : 'text-slate-500 dark:text-slate-400'
        }`}
      >
        {status?.text ?? ''}
      </div>

      {/* Search Blacklist */}
      <div className="relative mt-1.5">
        <Search
          aria-hidden="true"
          className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400"
        />
        <label htmlFor="popup-search-blacklist" className="sr-only">
          Search blacklisted addresses
        </label>
        <input
          id="popup-search-blacklist"
          type="search"
          value={searchQuery}
          onChange={(e) => setSearchQuery(e.target.value)}
          placeholder="Search blocked addresses..."
          autoComplete="off"
          spellCheck={false}
          className="w-full rounded-md border border-slate-300 bg-white py-1.5 pl-8 pr-2.5 text-xs text-slate-900 placeholder:text-slate-400 focus:border-[#0f6cbd] focus:outline-none focus:ring-2 focus:ring-[#0f6cbd]/20 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100 dark:placeholder:text-slate-500"
        />
      </div>

      {/* Blacklist List */}
      <div className="mt-2.5 h-56 overflow-y-auto rounded-md border border-slate-200 bg-slate-50 dark:border-slate-800 dark:bg-slate-950">
        {blacklist.length === 0 ? (
          <div className="flex h-full items-center justify-center px-4 text-center text-xs text-slate-500 dark:text-slate-400">
            No blacklisted addresses yet. Add one above or click × beside an Outlook suggestion.
          </div>
        ) : filtered.length === 0 ? (
          <div className="flex h-full items-center justify-center px-4 text-center text-xs text-slate-500 dark:text-slate-400">
            No addresses match "{searchQuery.trim()}".
          </div>
        ) : (
          <ul aria-label="Blacklisted email addresses" className="divide-y divide-slate-200 dark:divide-slate-800">
            {filtered.map((email) => (
              <li
                key={email}
                className="flex items-center justify-between gap-2 px-3 py-2 text-xs"
              >
                <span
                  title={email}
                  className="truncate font-mono text-[12px] text-slate-800 dark:text-slate-200"
                >
                  {email}
                </span>
                <button
                  type="button"
                  onClick={() => handleRemoveOne(email)}
                  aria-label={`Remove ${email} from blacklist`}
                  title={`Remove ${email}`}
                  className="inline-flex h-6 w-6 shrink-0 items-center justify-center rounded text-sm font-semibold text-slate-500 transition-colors hover:bg-[#c42b1c]/10 hover:text-[#c42b1c] dark:text-slate-400 dark:hover:bg-[#f1707b]/15 dark:hover:text-[#f1707b]"
                >
                  ×
                </button>
              </li>
            ))}
          </ul>
        )}
      </div>

      {/* Inline Two-Step Clear Confirmation */}
      {confirmClearOpen && (
        <div
          role="alert"
          className="mt-2.5 flex items-center justify-between gap-2 rounded-md border border-[#c42b1c]/40 bg-[#c42b1c]/10 px-3 py-2 text-xs text-slate-900 dark:border-[#f1707b]/40 dark:bg-[#f1707b]/15 dark:text-slate-100"
        >
          <span>Remove all {blacklist.length} blocked address(es)?</span>
          <div className="flex items-center gap-1.5 shrink-0">
            <button
              type="button"
              onClick={handleConfirmClear}
              className="rounded bg-[#c42b1c] px-2.5 py-1 text-xs font-semibold text-white hover:bg-[#a4262c]"
            >
              Confirm
            </button>
            <button
              type="button"
              onClick={() => setConfirmClearOpen(false)}
              className="rounded border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200 dark:hover:bg-slate-800"
            >
              Cancel
            </button>
          </div>
        </div>
      )}

      {/* Footer Actions */}
      <div className="mt-3 flex flex-col gap-2.5 border-t border-slate-200 pt-3 dark:border-slate-800">
        <div className="grid grid-cols-3 gap-1.5">
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="inline-flex items-center justify-center gap-1 rounded-md border border-slate-200 bg-slate-50 px-2 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
          >
            <Upload className="h-3.5 w-3.5" />
            <span>Import</span>
          </button>
          <button
            type="button"
            disabled={blacklist.length === 0}
            onClick={handleExport}
            className="inline-flex items-center justify-center gap-1 rounded-md border border-slate-200 bg-slate-50 px-2 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-100 disabled:cursor-not-allowed disabled:opacity-45 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700 whitespace-nowrap"
          >
            <Download className="h-3.5 w-3.5" />
            <span>Export</span>
          </button>
          <button
            type="button"
            disabled={blacklist.length === 0}
            onClick={() => setConfirmClearOpen(true)}
            className="inline-flex items-center justify-center gap-1 rounded-md border border-slate-200 bg-transparent px-2 py-1.5 text-xs font-medium text-[#c42b1c] transition-colors hover:border-[#c42b1c] hover:bg-[#c42b1c]/10 disabled:cursor-not-allowed disabled:opacity-45 dark:border-slate-700 dark:text-[#f1707b] dark:hover:border-[#f1707b] dark:hover:bg-[#f1707b]/15 whitespace-nowrap"
          >
            <Trash2 className="h-3.5 w-3.5" />
            <span>Clear All</span>
          </button>
          <input
            ref={fileInputRef}
            type="file"
            accept=".json,application/json"
            onChange={handleImportChange}
            className="hidden"
          />
        </div>

        <div className="flex items-center justify-between text-[11px] text-slate-500 dark:text-slate-400">
          <label className="inline-flex cursor-pointer items-center gap-1.5">
            <input
              type="checkbox"
              checked={debugMode}
              onChange={(e) => onToggleDebugMode(e.target.checked)}
              className="h-3.5 w-3.5 rounded border-slate-300 text-[#0f6cbd] focus:ring-[#0f6cbd]"
            />
            <span>Diagnostic logging</span>
          </label>
          <span>Stored locally only</span>
        </div>
      </div>
    </aside>
  );
}
