import React, { useState } from 'react';
import { Check, Copy, RotateCcw } from 'lucide-react';

interface ChecklistItem {
  id: string;
  section: string;
  text: string;
}

const TESTING_CHECKLIST: ChecklistItem[] = [
  {
    id: 'popup-add',
    section: 'Popup & Local Storage',
    text: 'Open the popup and manually add a non-sensitive test address (e.g. test.unwanted@example.com).',
  },
  {
    id: 'popup-dupe-invalid',
    section: 'Popup & Local Storage',
    text: 'Confirm duplicate case-insensitive entries are rejected and display-name-only input fails validation.',
  },
  {
    id: 'popup-json',
    section: 'Popup & Local Storage',
    text: 'Search the blacklist, export to JSON, clear all via the two-step confirmation, and re-import the JSON file.',
  },
  {
    id: 'outlook-to',
    section: 'Outlook Detection & Filtering',
    text: 'Open Outlook on the web, compose a new email, type into To, and confirm × appears beside rows exposing an email.',
  },
  {
    id: 'outlook-click-x',
    section: 'Outlook Detection & Filtering',
    text: 'Click × on a test suggestion: row disappears immediately, toast appears, and recipient is NOT selected.',
  },
  {
    id: 'outlook-shared-name',
    section: 'Outlook Detection & Filtering',
    text: 'Re-type the same prefix: blacklisted address remains hidden while other contacts with the same display name remain visible.',
  },
  {
    id: 'outlook-cc-bcc',
    section: 'Outlook Detection & Filtering',
    text: 'Repeat filtering and × removal inside both Cc and Bcc recipient fields.',
  },
  {
    id: 'edge-keyboard',
    section: 'Edge Cases & Themes',
    text: 'Verify ArrowDown, ArrowUp, and Enter still select non-blacklisted recipients without triggering × or sending.',
  },
  {
    id: 'edge-themes',
    section: 'Edge Cases & Themes',
    text: 'Toggle Outlook between Light and Dark themes and verify × button and popup legibility.',
  },
  {
    id: 'edge-virtualization',
    section: 'Edge Cases & Themes',
    text: 'Scroll or refine typing in a long suggestion list to verify recycled DOM elements stay visible for non-blacklisted contacts.',
  },
];

const FREEZE_SNIPPET = 'setTimeout(() => { debugger; }, 5000);';

interface GuideViewProps {
  checkedIds: string[];
  onToggleChecklistItem: (id: string) => void;
  onResetChecklist: () => void;
}

export function GuideView({
  checkedIds,
  onToggleChecklistItem,
  onResetChecklist,
}: GuideViewProps) {
  const [browserTab, setBrowserTab] = useState<'edge' | 'chrome'>('edge');
  const [copiedFreeze, setCopiedFreeze] = useState(false);

  const checkedSet = new Set(checkedIds);

  const copyFreezeSnippet = async () => {
    try {
      await navigator.clipboard.writeText(FREEZE_SNIPPET);
      setCopiedFreeze(true);
      window.setTimeout(() => setCopiedFreeze(false), 2000);
    } catch {
      setCopiedFreeze(false);
    }
  };

  const sections = ['Popup & Local Storage', 'Outlook Detection & Filtering', 'Edge Cases & Themes'];

  return (
    <div className="flex flex-col gap-6">
      <div className="grid grid-cols-1 gap-6 lg:grid-cols-12">
        {/* Unpacked Installation Instructions */}
        <section
          aria-label="Installation instructions"
          className="flex flex-col gap-4 rounded-lg border border-slate-200 bg-white p-5 lg:col-span-6 dark:border-slate-800 dark:bg-slate-900"
        >
          <div className="flex flex-wrap items-center justify-between gap-3">
            <h2 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
              Install Unpacked Extension
            </h2>

            <div className="inline-flex rounded-lg bg-slate-100 p-1 dark:bg-slate-800">
              <button
                type="button"
                onClick={() => setBrowserTab('edge')}
                className={`rounded-md px-3 py-1 text-xs font-medium transition-colors whitespace-nowrap ${
                  browserTab === 'edge'
                    ? 'bg-white text-slate-900 shadow-sm dark:bg-slate-950 dark:text-slate-100'
                    : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-100'
                }`}
              >
                Microsoft Edge
              </button>
              <button
                type="button"
                onClick={() => setBrowserTab('chrome')}
                className={`rounded-md px-3 py-1 text-xs font-medium transition-colors whitespace-nowrap ${
                  browserTab === 'chrome'
                    ? 'bg-white text-slate-900 shadow-sm dark:bg-slate-950 dark:text-slate-100'
                    : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-100'
                }`}
              >
                Google Chrome
              </button>
            </div>
          </div>

          {browserTab === 'edge' ? (
            <ol className="space-y-2.5 text-xs leading-relaxed text-slate-700 dark:text-slate-300">
              <li>
                <strong className="font-semibold text-slate-900 dark:text-slate-100">01. Extract the bundle:</strong>{' '}
                Download the ZIP using the top bar button and unzip the <code className="font-mono">autocomplete-manager-for-outlook</code> folder.
              </li>
              <li>
                <strong className="font-semibold text-slate-900 dark:text-slate-100">02. Open Extensions:</strong>{' '}
                Navigate to <code className="font-mono">edge://extensions/</code> in Microsoft Edge.
              </li>
              <li>
                <strong className="font-semibold text-slate-900 dark:text-slate-100">03. Enable Developer mode:</strong>{' '}
                Toggle <em>Developer mode</em> on in the left sidebar or top-right panel.
              </li>
              <li>
                <strong className="font-semibold text-slate-900 dark:text-slate-100">04. Load unpacked:</strong>{' '}
                Click <strong>Load unpacked</strong> and select the unzipped <code className="font-mono">autocomplete-manager-for-outlook</code> folder containing <code className="font-mono">manifest.json</code>.
              </li>
              <li>
                <strong className="font-semibold text-slate-900 dark:text-slate-100">05. Verify permissions & pin:</strong>{' '}
                Review that only <em>storage</em> and Outlook host matches are listed, then pin the toolbar icon to open the popup anytime.
              </li>
            </ol>
          ) : (
            <ol className="space-y-2.5 text-xs leading-relaxed text-slate-700 dark:text-slate-300">
              <li>
                <strong className="font-semibold text-slate-900 dark:text-slate-100">01. Extract the bundle:</strong>{' '}
                Download the ZIP using the top bar button and unzip the <code className="font-mono">autocomplete-manager-for-outlook</code> folder.
              </li>
              <li>
                <strong className="font-semibold text-slate-900 dark:text-slate-100">02. Open Extensions:</strong>{' '}
                Navigate to <code className="font-mono">chrome://extensions/</code> in Google Chrome.
              </li>
              <li>
                <strong className="font-semibold text-slate-900 dark:text-slate-100">03. Enable Developer mode:</strong>{' '}
                Switch on <em>Developer mode</em> in the top-right corner.
              </li>
              <li>
                <strong className="font-semibold text-slate-900 dark:text-slate-100">04. Load unpacked:</strong>{' '}
                Click <strong>Load unpacked</strong> and select the extracted folder containing <code className="font-mono">manifest.json</code>.
              </li>
              <li>
                <strong className="font-semibold text-slate-900 dark:text-slate-100">05. Refresh Outlook:</strong>{' '}
                Reload any already-open Outlook tab so <code className="font-mono">content.js</code> attaches cleanly.
              </li>
            </ol>
          )}
        </section>

        {/* DevTools Debugging Guide */}
        <section
          aria-label="DevTools debugging instructions"
          className="flex flex-col gap-4 rounded-lg border border-slate-200 bg-white p-5 lg:col-span-6 dark:border-slate-800 dark:bg-slate-900"
        >
          <h2 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
            Debugging with Browser DevTools
          </h2>

          <div className="space-y-3 text-xs leading-relaxed text-slate-700 dark:text-slate-300">
            <div>
              <h3 className="font-semibold text-slate-900 dark:text-slate-100">
                1. Enable Diagnostic Logging
              </h3>
              <p className="mt-0.5 text-slate-600 dark:text-slate-400">
                Open the extension popup and check <strong>Diagnostic logging</strong>. Press{' '}
                <code className="font-mono">F12</code> in Outlook, open the Console tab, and filter
                for <code className="font-mono">[OAM Debug]</code> to see detected fields, listboxes,
                and skipped rows.
              </p>
            </div>

            <div>
              <h3 className="font-semibold text-slate-900 dark:text-slate-100">
                2. Freeze Disappearing Autocomplete Dropdowns
              </h3>
              <p className="mt-0.5 text-slate-600 dark:text-slate-400">
                Outlook closes its dropdown as soon as DevTools takes focus. Run this command in
                the DevTools Console, then click the To field and type:
              </p>
              <div className="mt-2 flex items-center justify-between gap-2 rounded-md bg-slate-950 px-3 py-2 font-mono text-xs text-slate-100">
                <code className="truncate">{FREEZE_SNIPPET}</code>
                <button
                  type="button"
                  onClick={copyFreezeSnippet}
                  className="inline-flex items-center gap-1 rounded bg-slate-800 px-2 py-1 text-[11px] font-sans font-medium text-slate-200 hover:bg-slate-700 shrink-0"
                >
                  {copiedFreeze ? <Check className="h-3 w-3 text-emerald-400" /> : <Copy className="h-3 w-3" />}
                  <span>{copiedFreeze ? 'Copied' : 'Copy'}</span>
                </button>
              </div>
              <p className="mt-1.5 text-slate-600 dark:text-slate-400">
                After 5 seconds execution pauses with the dropdown open. Use the element picker
                (<code className="font-mono">Ctrl+Shift+C</code>) to inspect the row and copy its
                redacted <code className="font-mono">outerHTML</code> into the DOM Inspector tab.
              </p>
            </div>

            <div>
              <h3 className="font-semibold text-slate-900 dark:text-slate-100">
                3. Reload After Editing Selectors
              </h3>
              <p className="mt-0.5 text-slate-600 dark:text-slate-400">
                After updating <code className="font-mono">content.js</code> or{' '}
                <code className="font-mono">manifest.json</code>, click the Reload icon on the
                extension card in <code className="font-mono">edge://extensions/</code> or{' '}
                <code className="font-mono">chrome://extensions/</code>, then refresh Outlook.
              </p>
            </div>
          </div>
        </section>
      </div>

      {/* Interactive Testing Checklist */}
      <section
        aria-label="Interactive testing checklist"
        className="rounded-lg border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900"
      >
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 pb-3.5 dark:border-slate-800">
          <div>
            <h2 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
              Pre-Deployment Testing Checklist
            </h2>
            <p className="mt-0.5 text-xs text-slate-500 dark:text-slate-400">
              Test with non-sensitive addresses first before using on confidential work correspondence.
            </p>
          </div>
          <div className="flex items-center gap-3">
            <span
              data-testid="checklist-progress"
              className="text-xs font-semibold text-[#0f6cbd] tabular-nums dark:text-[#479ef5]"
            >
              {checkedIds.length} / {TESTING_CHECKLIST.length} verified
            </span>
            <button
              type="button"
              onClick={onResetChecklist}
              disabled={checkedIds.length === 0}
              className="inline-flex items-center gap-1 rounded-md border border-slate-200 px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:bg-slate-50 disabled:opacity-45 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800"
            >
              <RotateCcw className="h-3.5 w-3.5" />
              <span>Reset</span>
            </button>
          </div>
        </div>

        <div className="mt-4 grid grid-cols-1 gap-6 md:grid-cols-3">
          {sections.map((section) => {
            const items = TESTING_CHECKLIST.filter((i) => i.section === section);
            return (
              <div key={section} className="space-y-2.5">
                <h3 className="text-xs font-semibold text-slate-900 dark:text-slate-100">
                  {section}
                </h3>
                <ul className="space-y-2">
                  {items.map((item) => {
                    const isChecked = checkedSet.has(item.id);
                    return (
                      <li key={item.id}>
                        <label className="flex cursor-pointer items-start gap-2.5 text-xs leading-relaxed text-slate-700 dark:text-slate-300">
                          <input
                            type="checkbox"
                            checked={isChecked}
                            onChange={() => onToggleChecklistItem(item.id)}
                            className="mt-0.5 h-4 w-4 shrink-0 rounded border-slate-300 text-[#0f6cbd] focus:ring-[#0f6cbd]"
                          />
                          <span className={isChecked ? 'line-through opacity-60' : ''}>
                            {item.text}
                          </span>
                        </label>
                      </li>
                    );
                  })}
                </ul>
              </div>
            );
          })}
        </div>
      </section>
    </div>
  );
}
