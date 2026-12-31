import React, { useMemo, useRef, useState } from 'react';
import { Moon, Send, Sun, X } from 'lucide-react';
import {
  MOCK_OUTLOOK_DIRECTORY,
  type MockDirectoryEntry,
} from '../data/mockDirectory';
import { normalizeEmail } from '../utils/blacklist';

type RecipientField = 'to' | 'cc' | 'bcc';

interface SelectedRecipient {
  id: string;
  displayName: string;
  email: string;
}

interface OutlookSimulatorProps {
  blacklist: string[];
  debugMode: boolean;
  workspaceDark: boolean;
  onBlacklistEmail: (email: string) => void;
  onUnblacklistEmail: (email: string) => void;
  onDebugEvent?: (message: string) => void;
  debugLogs: string[];
  onClearDebugLogs: () => void;
}

const QUICK_SCENARIOS = [
  { label: 'Try "john"', hint: 'Shared display name + name-only entry', field: 'to' as RecipientField, query: 'john' },
  { label: 'Try "sarah"', hint: 'Email exposed in aria-label attribute', field: 'cc' as RecipientField, query: 'sarah' },
  { label: 'Try "hr"', hint: 'Pre-blocked mistyped address vs valid desk', field: 'bcc' as RecipientField, query: 'hr' },
];

export function OutlookSimulator({
  blacklist,
  debugMode,
  workspaceDark,
  onBlacklistEmail,
  onUnblacklistEmail,
  onDebugEvent,
  debugLogs,
  onClearDebugLogs,
}: OutlookSimulatorProps) {
  const [outlookDarkOverride, setOutlookDarkOverride] = useState<boolean | null>(null);
  const outlookDark = outlookDarkOverride ?? workspaceDark;
  const [activeField, setActiveField] = useState<RecipientField | null>(null);
  const [showHidden, setShowHidden] = useState(false);
  const [queries, setQueries] = useState<Record<RecipientField, string>>({
    to: '',
    cc: '',
    bcc: '',
  });
  const [recipients, setRecipients] = useState<Record<RecipientField, SelectedRecipient[]>>({
    to: [],
    cc: [],
    bcc: [],
  });
  const [subject, setSubject] = useState('Q3 Project Review');
  const [body, setBody] = useState(
    'Hi team,\n\nSharing the updated schedule for next week. Notice how the extension never scans or modifies this message body.'
  );
  const [highlightedIndex, setHighlightedIndex] = useState(0);
  const [toastMessage, setToastMessage] = useState<string | null>(null);
  const [sendNotice, setSendNotice] = useState<string | null>(null);

  const toastTimerRef = useRef<number | null>(null);
  const inputRefs = useRef<Record<RecipientField, HTMLInputElement | null>>({
    to: null,
    cc: null,
    bcc: null,
  });

  const blacklistSet = useMemo(
    () => new Set(blacklist.map((item) => item.toLowerCase())),
    [blacklist]
  );

  const showToast = (msg: string) => {
    setToastMessage(msg);
    if (toastTimerRef.current) {
      window.clearTimeout(toastTimerRef.current);
    }
    toastTimerRef.current = window.setTimeout(() => {
      setToastMessage(null);
    }, 2800);
  };

  const getSuggestionsForField = (field: RecipientField) => {
    const q = queries[field].trim().toLowerCase();
    const alreadySelected = new Set(
      recipients[field].map((r) => r.email.toLowerCase())
    );

    const matching = MOCK_OUTLOOK_DIRECTORY.filter((entry) => {
      if (entry.email && alreadySelected.has(entry.email.toLowerCase())) {
        return false;
      }
      if (!q) {
        return true;
      }
      return (
        entry.displayName.toLowerCase().includes(q) ||
        (entry.email && entry.email.toLowerCase().includes(q)) ||
        entry.department.toLowerCase().includes(q)
      );
    });

    const visible: MockDirectoryEntry[] = [];
    const hidden: MockDirectoryEntry[] = [];

    for (const entry of matching) {
      const normalized = entry.email ? normalizeEmail(entry.email) : null;
      if (normalized && blacklistSet.has(normalized)) {
        hidden.push(entry);
        continue;
      }
      visible.push(entry);
    }

    const displayed = showHidden && hidden.length > 0 ? [...visible, ...hidden] : visible;

    return {
      visible,
      hidden,
      displayed,
      hiddenCount: hidden.length,
      totalMatched: matching.length,
    };
  };

  const activeSuggestions = activeField
    ? getSuggestionsForField(activeField)
    : { visible: [], hidden: [], displayed: [], hiddenCount: 0, totalMatched: 0 };

  const closeDropdown = () => {
    setActiveField(null);
    setShowHidden(false);
  };

  const handleSelectRecipient = (field: RecipientField, entry: MockDirectoryEntry) => {
    const resolvedEmail = entry.email ?? `${entry.displayName.toLowerCase().replace(/\s+/g, '.')}@external-directory`;
    setRecipients((prev) => ({
      ...prev,
      [field]: [
        ...prev[field],
        {
          id: `${entry.id}-${Date.now()}`,
          displayName: entry.displayName,
          email: resolvedEmail,
        },
      ],
    }));
    setQueries((prev) => ({ ...prev, [field]: '' }));
    setHighlightedIndex(0);
    setShowHidden(false);
    onDebugEvent?.(`Selected recipient "${entry.displayName}" in ${field.toUpperCase()} field.`);
    inputRefs.current[field]?.focus();
  };

  const handleRemoveRecipientChip = (field: RecipientField, id: string) => {
    setRecipients((prev) => ({
      ...prev,
      [field]: prev[field].filter((r) => r.id !== id),
    }));
  };

  const handleHideSuggestion = (
    event: React.MouseEvent | React.PointerEvent,
    entry: MockDirectoryEntry
  ) => {
    event.preventDefault();
    event.stopPropagation();

    const normalized = entry.email ? normalizeEmail(entry.email) : null;
    if (!normalized) {
      return;
    }

    onBlacklistEmail(normalized);
    onDebugEvent?.(`Blacklisted and hid suggestion: ${normalized}`);
    showToast(`Hidden ${normalized} from suggestions`);
    setHighlightedIndex(0);
  };

  const handleRestoreSuggestion = (
    event: React.MouseEvent | React.PointerEvent,
    entry: MockDirectoryEntry
  ) => {
    event.preventDefault();
    event.stopPropagation();

    const normalized = entry.email ? normalizeEmail(entry.email) : null;
    if (!normalized) {
      return;
    }

    onUnblacklistEmail(normalized);
    onDebugEvent?.(`Restored suggestion from blacklist: ${normalized}`);
    showToast(`Restored ${normalized} to suggestions`);
    setHighlightedIndex(0);
  };

  const handleKeyDown = (field: RecipientField, event: React.KeyboardEvent<HTMLInputElement>) => {
    const { displayed } = getSuggestionsForField(field);
    if (event.key === 'ArrowDown') {
      event.preventDefault();
      if (displayed.length > 0) {
        setHighlightedIndex((prev) => (prev + 1) % displayed.length);
      }
    } else if (event.key === 'ArrowUp') {
      event.preventDefault();
      if (displayed.length > 0) {
        setHighlightedIndex((prev) => (prev - 1 + displayed.length) % displayed.length);
      }
    } else if (event.key === 'Enter') {
      if (activeField === field && displayed.length > 0) {
        event.preventDefault();
        const chosen = displayed[Math.min(highlightedIndex, displayed.length - 1)];
        if (chosen) {
          handleSelectRecipient(field, chosen);
        }
      }
    } else if (event.key === 'Escape') {
      closeDropdown();
    } else if (
      event.key === 'Backspace' &&
      queries[field] === '' &&
      recipients[field].length > 0
    ) {
      setRecipients((prev) => ({
        ...prev,
        [field]: prev[field].slice(0, -1),
      }));
    }
  };

  const runQuickScenario = (field: RecipientField, query: string) => {
    setQueries((prev) => ({ ...prev, [field]: query }));
    setActiveField(field);
    setShowHidden(false);
    setHighlightedIndex(0);
    onDebugEvent?.(`Recipient field interaction (${field.toUpperCase()}): query "${query}"`);
    window.setTimeout(() => {
      inputRefs.current[field]?.focus();
    }, 0);
  };

  const handleSimulateSend = () => {
    const total = recipients.to.length + recipients.cc.length + recipients.bcc.length;
    if (total === 0) {
      setSendNotice('Add at least one recipient before testing send.');
    } else {
      setSendNotice(`Simulated draft check passed for ${total} selected recipient(s). Nothing is transmitted.`);
    }
    window.setTimeout(() => setSendNotice(null), 3200);
  };

  const surfaceBg = outlookDark
    ? 'bg-[#1f1f1f] text-[#f3f2f1] border-[#3b3a39]'
    : 'bg-white text-[#242424] border-slate-200';
  const headerBarBg = outlookDark
    ? 'bg-[#292827] border-[#3b3a39]'
    : 'bg-[#f3f2f1] border-slate-200';
  const rowBorder = outlookDark ? 'border-[#3b3a39]' : 'border-slate-200';
  const mutedText = outlookDark ? 'text-[#a19f9d]' : 'text-slate-500';
  const chipBg = outlookDark
    ? 'bg-[#323130] text-[#f3f2f1] border-[#484644]'
    : 'bg-[#eff6fc] text-[#0f6cbd] border-[#cfe4fa]';
  const dropdownBg = outlookDark
    ? 'bg-[#292827] border-[#484644] text-[#f3f2f1]'
    : 'bg-white border-slate-200 text-[#242424]';

  const fieldLabels: { key: RecipientField; label: string; aria: string }[] = [
    { key: 'to', label: 'To', aria: 'To recipients' },
    { key: 'cc', label: 'Cc', aria: 'Cc recipients' },
    { key: 'bcc', label: 'Bcc', aria: 'Bcc recipients' },
  ];

  return (
    <section className="flex flex-col gap-3.5" aria-label="Outlook web compose simulator">
      {/* Outlook Compose Window */}
      <div
        className={`relative overflow-visible rounded-lg border shadow-sm ${surfaceBg}`}
        data-testid="outlook-compose-window"
      >
        {/* Simulated Browser / Outlook Bar */}
        <div className={`flex flex-wrap items-center justify-between gap-2 border-b px-4 py-2.5 rounded-t-lg ${headerBarBg}`}>
          <div className="flex items-center gap-2.5 min-w-0">
            <span className="text-xs font-semibold tracking-tight text-[#0f6cbd] dark:text-[#479ef5] whitespace-nowrap">
              Outlook on the web
            </span>
            <span className={`hidden sm:inline text-xs truncate font-mono ${mutedText}`}>
              https://outlook.office.com/mail/compose
            </span>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => setOutlookDarkOverride(!outlookDark)}
              className={`inline-flex items-center gap-1.5 rounded border px-2.5 py-1.5 text-xs font-medium whitespace-nowrap ${
                outlookDark
                  ? 'border-[#484644] bg-[#323130] text-[#f3f2f1] hover:bg-[#3b3a39]'
                  : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-50'
              }`}
              aria-pressed={outlookDark}
            >
              {outlookDark ? <Sun className="h-3.5 w-3.5" /> : <Moon className="h-3.5 w-3.5" />}
              <span>{outlookDark ? 'Light Theme' : 'Dark Theme'}</span>
            </button>
            <button
              type="button"
              onClick={handleSimulateSend}
              className="inline-flex items-center gap-1.5 rounded bg-[#0f6cbd] px-3 py-1.5 text-xs font-semibold text-white transition-colors hover:bg-[#115ea3] whitespace-nowrap"
            >
              <Send className="h-3.5 w-3.5" />
              <span>Send</span>
            </button>
          </div>
        </div>

        {sendNotice && (
          <div
            role="status"
            className={`border-b px-4 py-2 text-xs ${
              outlookDark
                ? 'border-[#3b3a39] bg-[#252423] text-[#7ec0ff]'
                : 'border-slate-200 bg-[#eff6fc] text-[#0f6cbd]'
            }`}
          >
            {sendNotice}
          </div>
        )}

        {/* Recipient Fields (To, Cc, Bcc) */}
        <div className="px-4 py-1">
          {fieldLabels.map(({ key, label, aria }) => {
            const isOpen = activeField === key;
            const fieldData = isOpen ? activeSuggestions : null;

            return (
              <div
                key={key}
                className={`relative flex flex-wrap items-center gap-2 border-b py-2 ${rowBorder}`}
              >
                <label
                  htmlFor={`sim-field-${key}`}
                  className={`w-10 shrink-0 text-xs font-semibold ${mutedText}`}
                >
                  {label}
                </label>

                <div className="flex flex-1 flex-wrap items-center gap-1.5 min-w-[180px]">
                  {recipients[key].map((chip) => (
                    <span
                      key={chip.id}
                      className={`inline-flex items-center gap-1.5 rounded border px-2 py-0.5 text-xs font-medium ${chipBg}`}
                    >
                      <span>{chip.displayName}</span>
                      <button
                        type="button"
                        onClick={() => handleRemoveRecipientChip(key, chip.id)}
                        aria-label={`Remove selected recipient ${chip.displayName} from ${label}`}
                        className="rounded p-0.5 opacity-75 hover:opacity-100"
                      >
                        <X className="h-3 w-3" />
                      </button>
                    </span>
                  ))}

                  <input
                    id={`sim-field-${key}`}
                    ref={(el) => {
                      inputRefs.current[key] = el;
                    }}
                    type="text"
                    role="combobox"
                    aria-label={aria}
                    aria-expanded={isOpen}
                    aria-controls={isOpen ? `sim-listbox-${key}` : undefined}
                    aria-autocomplete="list"
                    value={queries[key]}
                    placeholder={`Type name or email (e.g. john, sarah, hr)`}
                    autoComplete="off"
                    onFocus={() => {
                      if (activeField !== key) {
                        setShowHidden(false);
                      }
                      setActiveField(key);
                      setHighlightedIndex(0);
                      onDebugEvent?.(`Focused ${label} recipient input.`);
                    }}
                    onChange={(e) => {
                      const val = e.target.value;
                      setQueries((prev) => ({ ...prev, [key]: val }));
                      setActiveField(key);
                      setHighlightedIndex(0);
                      onDebugEvent?.(`Typed "${val}" in ${label} field.`);
                    }}
                    onKeyDown={(e) => handleKeyDown(key, e)}
                    className={`flex-1 min-w-[140px] bg-transparent py-1 text-sm focus:outline-none ${
                      outlookDark
                        ? 'text-[#f3f2f1] placeholder:text-[#797775]'
                        : 'text-[#242424] placeholder:text-slate-400'
                    }`}
                  />
                </div>

                {/* Autocomplete Suggestions Dropdown */}
                {isOpen && fieldData && (
                  <div
                    id={`sim-listbox-${key}`}
                    role="listbox"
                    aria-label={`${label} recipient suggestions`}
                    className={`absolute left-10 right-0 top-full z-30 mt-1 max-h-80 overflow-y-auto rounded-md border shadow-lg ${dropdownBg}`}
                  >
                    <div
                      className={`flex items-center justify-between border-b px-3 py-1.5 text-[11px] ${rowBorder} ${mutedText}`}
                    >
                      <span>
                        Suggested people ({fieldData.visible.length} shown
                        {fieldData.hiddenCount > 0
                          ? ` · ${fieldData.hiddenCount} hidden by blacklist`
                          : ''}
                        )
                      </span>
                      <button
                        type="button"
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={closeDropdown}
                        className="text-[11px] font-medium hover:underline"
                      >
                        Close
                      </button>
                    </div>

                    {fieldData.displayed.length === 0 ? (
                      <div className={`px-3 py-4 text-xs ${mutedText}`}>
                        {fieldData.hiddenCount > 0
                          ? `All ${fieldData.hiddenCount} matching suggestion(s) are hidden by your local blacklist.`
                          : 'No matching directory suggestions.'}
                      </div>
                    ) : (
                      fieldData.displayed.map((entry, idx) => {
                        const isHighlighted = idx === highlightedIndex;
                        const normalized = entry.email ? normalizeEmail(entry.email) : null;
                        const isRevealedHidden = Boolean(normalized && blacklistSet.has(normalized));
                        const hasReliableEmail = Boolean(entry.email);
                        const optionAria =
                          entry.exposureMode === 'attribute-only' && entry.email
                            ? `${entry.displayName}, ${entry.email}`
                            : entry.email
                              ? `${entry.displayName} ${entry.email}`
                              : `${entry.displayName}, ${entry.department}`;

                        return (
                          <div
                            key={entry.id}
                            role="option"
                            aria-selected={isHighlighted}
                            aria-label={optionAria}
                            onMouseEnter={() => setHighlightedIndex(idx)}
                            onMouseDown={(e) => {
                              // Keep input focused when clicking suggestion row
                              e.preventDefault();
                            }}
                            onClick={() => handleSelectRecipient(key, entry)}
                            className={`relative flex cursor-pointer items-center justify-between gap-3 px-3 py-2.5 text-left transition-colors ${
                              isRevealedHidden ? 'pr-20 opacity-80' : 'pr-11'
                            } ${
                              isHighlighted
                                ? outlookDark
                                  ? 'bg-[#323130]'
                                  : 'bg-[#eff6fc]'
                                : isRevealedHidden
                                  ? outlookDark
                                    ? 'bg-[#252423] hover:bg-[#323130]'
                                    : 'bg-slate-50/90 hover:bg-slate-100/80'
                                  : outlookDark
                                    ? 'hover:bg-[#323130]'
                                    : 'hover:bg-slate-50'
                            }`}
                          >
                            <div className="flex items-center gap-2.5 min-w-0">
                              <span
                                aria-hidden="true"
                                className={`flex h-7 w-7 shrink-0 items-center justify-center rounded-full text-xs font-semibold ${
                                  isRevealedHidden
                                    ? outlookDark
                                      ? 'bg-[#3b3a39] text-[#c8c6c4]'
                                      : 'bg-slate-200 text-slate-600'
                                    : outlookDark
                                      ? 'bg-[#0f6cbd]/30 text-[#7ec0ff]'
                                      : 'bg-[#cfe4fa] text-[#0f6cbd]'
                                }`}
                              >
                                {entry.initials}
                              </span>
                              <div className="min-w-0">
                                <div className="flex items-center gap-1.5 truncate text-sm font-medium leading-tight">
                                  <span className="truncate">{entry.displayName}</span>
                                  {isRevealedHidden && (
                                    <span className={`shrink-0 text-[11px] font-normal ${mutedText}`}>
                                      · Hidden
                                    </span>
                                  )}
                                </div>
                                <div className={`truncate text-xs ${mutedText}`}>
                                  {entry.exposureMode === 'visible-text' && entry.email ? (
                                    <span className="font-mono">{entry.email}</span>
                                  ) : entry.exposureMode === 'attribute-only' ? (
                                    <span>{entry.department} · email in aria-label</span>
                                  ) : (
                                    <span>{entry.department}</span>
                                  )}
                                </div>
                              </div>
                            </div>

                            {isRevealedHidden && entry.email ? (
                              <button
                                type="button"
                                tabIndex={-1}
                                data-oam-internal="true"
                                aria-label={`Restore ${entry.email} to suggestions`}
                                title={`Remove ${entry.email} from blacklist`}
                                onPointerDown={(e) => {
                                  e.preventDefault();
                                  e.stopPropagation();
                                }}
                                onMouseDown={(e) => {
                                  e.preventDefault();
                                  e.stopPropagation();
                                }}
                                onClick={(e) => handleRestoreSuggestion(e, entry)}
                                className={`absolute right-2.5 top-1/2 -translate-y-1/2 inline-flex h-6 items-center justify-center rounded border px-2 text-[11px] font-semibold transition-colors whitespace-nowrap ${
                                  outlookDark
                                    ? 'border-[#484644] text-[#f3f2f1] hover:border-[#479ef5]/60 hover:bg-[#479ef5]/20 hover:text-[#7ec0ff]'
                                    : 'border-slate-300 text-slate-700 hover:border-[#0f6cbd]/50 hover:bg-[#0f6cbd]/10 hover:text-[#0f6cbd]'
                                }`}
                              >
                                Restore
                              </button>
                            ) : hasReliableEmail && entry.email ? (
                              <button
                                type="button"
                                tabIndex={-1}
                                data-oam-internal="true"
                                aria-label={`Hide ${entry.email} from suggestions`}
                                title={`Hide ${entry.email} from suggestions`}
                                onPointerDown={(e) => {
                                  e.preventDefault();
                                  e.stopPropagation();
                                }}
                                onMouseDown={(e) => {
                                  e.preventDefault();
                                  e.stopPropagation();
                                }}
                                onClick={(e) => handleHideSuggestion(e, entry)}
                                className={`absolute right-2.5 top-1/2 -translate-y-1/2 inline-flex h-6 w-6 items-center justify-center rounded border border-transparent text-base font-semibold leading-none transition-colors ${
                                  outlookDark
                                    ? 'text-[#c8c6c4] hover:border-[#ff8a80]/40 hover:bg-[#ff8a80]/15 hover:text-[#ff8a80]'
                                    : 'text-slate-500 hover:border-[#c42b1c]/35 hover:bg-[#c42b1c]/10 hover:text-[#c42b1c]'
                                }`}
                              >
                                ×
                              </button>
                            ) : (
                              <span
                                className={`shrink-0 text-[11px] ${mutedText}`}
                                title="No email address exposed in DOM; removal button intentionally omitted."
                              >
                                Name only
                              </span>
                            )}
                          </div>
                        );
                      })
                    )}

                    {/* Show / Hide Hidden Suggestions Footer Bar */}
                    {fieldData.hiddenCount > 0 && (
                      <div
                        data-oam-internal="true"
                        className={`flex items-center justify-end border-t px-3 py-1.5 ${rowBorder}`}
                      >
                        <button
                          type="button"
                          tabIndex={-1}
                          aria-expanded={showHidden}
                          onPointerDown={(e) => {
                            e.preventDefault();
                            e.stopPropagation();
                          }}
                          onMouseDown={(e) => {
                            e.preventDefault();
                            e.stopPropagation();
                          }}
                          onClick={(e) => {
                            e.preventDefault();
                            e.stopPropagation();
                            setShowHidden((prev) => !prev);
                          }}
                          className={`inline-flex items-center rounded border px-2 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap ${
                            outlookDark
                              ? 'border-[#484644] text-[#f3f2f1] hover:bg-[#323130]'
                              : 'border-slate-300 text-slate-700 hover:bg-slate-100'
                          }`}
                        >
                          {showHidden
                            ? `Hide ${fieldData.hiddenCount} hidden`
                            : `Show ${fieldData.hiddenCount} hidden`}
                        </button>
                      </div>
                    )}
                  </div>
                )}
              </div>
            );
          })}

          {/* Subject Line */}
          <div className={`flex items-center gap-2 border-b py-2 ${rowBorder}`}>
            <label htmlFor="sim-subject" className="sr-only">
              Subject
            </label>
            <input
              id="sim-subject"
              type="text"
              value={subject}
              onFocus={closeDropdown}
              onChange={(e) => setSubject(e.target.value)}
              placeholder="Add a subject"
              className={`w-full bg-transparent py-1 text-sm font-medium focus:outline-none ${
                outlookDark ? 'text-[#f3f2f1]' : 'text-[#242424]'
              }`}
            />
          </div>

          {/* Message Body (Explicitly Excluded From Extension) */}
          <div className="py-3">
            <label htmlFor="sim-body" className="sr-only">
              Message body
            </label>
            <textarea
              id="sim-body"
              rows={5}
              value={body}
              onFocus={closeDropdown}
              onChange={(e) => setBody(e.target.value)}
              aria-label="Message body"
              className={`w-full resize-none bg-transparent text-sm leading-relaxed focus:outline-none ${
                outlookDark ? 'text-[#d2d0ce]' : 'text-slate-700'
              }`}
            />
          </div>
        </div>

        {/* Injected Confirmation Toast Preview */}
        {toastMessage && (
          <div
            role="status"
            aria-live="polite"
            className="absolute bottom-4 right-4 z-40 rounded-md border border-white/15 bg-[#242424] px-3.5 py-2.5 text-xs font-medium text-white shadow-lg"
          >
            {toastMessage}
          </div>
        )}
      </div>

      {/* Quick Test Scenarios Strip */}
      <div className="flex flex-wrap items-center gap-2">
        <span className="text-xs font-medium text-slate-500 dark:text-slate-400">
          Quick scenarios:
        </span>
        {QUICK_SCENARIOS.map((scenario) => (
          <button
            key={scenario.label}
            type="button"
            title={scenario.hint}
            onClick={() => runQuickScenario(scenario.field, scenario.query)}
            className="rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:border-[#0f6cbd] hover:text-[#0f6cbd] dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300 dark:hover:border-[#479ef5] dark:hover:text-[#479ef5] whitespace-nowrap shrink-0"
          >
            {scenario.label}
          </button>
        ))}
        <span className="text-xs text-slate-400 dark:text-slate-500">
          · Shared names, aria-label emails, and pre-blocked entries
        </span>
      </div>

      {/* Diagnostic Console Drawer — only rendered when user enables Diagnostic logging in popup */}
      {debugMode && (
        <div className="rounded-lg border border-slate-200 bg-slate-900 p-3.5 text-slate-200 dark:border-slate-700">
          <div className="mb-2 flex items-center justify-between">
            <span className="text-xs font-semibold text-slate-100">
              Diagnostic log output ([OAM Debug])
            </span>
            <button
              type="button"
              onClick={onClearDebugLogs}
              className="text-xs text-slate-400 hover:text-white"
            >
              Clear log
            </button>
          </div>
          {debugLogs.length === 0 ? (
            <p className="font-mono text-xs text-slate-400">
              Interact with To, Cc, or Bcc fields above to see live detection events.
            </p>
          ) : (
            <ul className="max-h-28 space-y-1 overflow-y-auto font-mono text-xs text-slate-300">
              {debugLogs.map((entry, idx) => (
                <li key={`${idx}-${entry}`}>{entry}</li>
              ))}
            </ul>
          )}
        </div>
      )}
    </section>
  );
}
