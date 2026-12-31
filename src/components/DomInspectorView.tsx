import React, { useMemo, useState } from 'react';
import { AlertTriangle, CheckCircle2, Info, RotateCcw } from 'lucide-react';
import {
  DEFAULT_ADAPTER_CONFIG,
  inspectSuggestionHtml,
  type OutlookAdapterConfig,
} from '../utils/blacklist';
import { HTML_INSPECTOR_PRESETS } from '../data/mockDirectory';

interface DomInspectorViewProps {
  adapterConfig: OutlookAdapterConfig;
  onUpdateAdapterConfig: (next: OutlookAdapterConfig) => void;
}

export function DomInspectorView({
  adapterConfig,
  onUpdateAdapterConfig,
}: DomInspectorViewProps) {
  const [htmlInput, setHtmlInput] = useState<string>(HTML_INSPECTOR_PRESETS[0].html);
  const [attrsDraft, setAttrsDraft] = useState<string>(
    adapterConfig.emailAttributeCandidates.join(', ')
  );

  const inspection = useMemo(
    () => inspectSuggestionHtml(htmlInput, adapterConfig.emailAttributeCandidates),
    [htmlInput, adapterConfig.emailAttributeCandidates]
  );

  const handleAttrsBlur = () => {
    const parsed = attrsDraft
      .split(',')
      .map((s) => s.trim())
      .filter(Boolean);
    onUpdateAdapterConfig({
      ...adapterConfig,
      emailAttributeCandidates:
        parsed.length > 0 ? parsed : DEFAULT_ADAPTER_CONFIG.emailAttributeCandidates,
    });
  };

  const handleReset = () => {
    onUpdateAdapterConfig(DEFAULT_ADAPTER_CONFIG);
    setAttrsDraft(DEFAULT_ADAPTER_CONFIG.emailAttributeCandidates.join(', '));
  };

  return (
    <div className="flex flex-col gap-6">
      {/* Transparent Disclosure of Unverified DOM Assumptions */}
      <div className="rounded-lg border border-slate-200 bg-white p-5 dark:border-slate-800 dark:bg-slate-900">
        <div className="flex items-start gap-3">
          <Info className="mt-0.5 h-5 w-5 shrink-0 text-[#0f6cbd] dark:text-[#479ef5]" />
          <div className="space-y-1.5">
            <h2 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
              Unverified Outlook DOM Assumptions
            </h2>
            <p className="text-xs leading-relaxed text-slate-600 dark:text-slate-400">
              Microsoft 365 Outlook on the web updates its Fluent UI markup across tenants and
              releases. This extension does not claim hardcoded Outlook CSS classes are verified.
              Instead, all selectors live in{' '}
              <code className="font-mono text-slate-800 dark:text-slate-200">OUTLOOK_ADAPTER</code>{' '}
              using ARIA combobox, listbox, and option semantics. If your live mailbox uses
              different attributes or hosts, adjust the rules below before downloading the ZIP.
            </p>
          </div>
        </div>
      </div>

      <div className="grid grid-cols-1 gap-6 lg:grid-cols-12">
        {/* Left Column: Live OUTLOOK_ADAPTER Configurator */}
        <section
          aria-label="Outlook adapter configuration"
          className="flex flex-col gap-4 rounded-lg border border-slate-200 bg-white p-5 lg:col-span-5 dark:border-slate-800 dark:bg-slate-900"
        >
          <div className="flex items-center justify-between gap-2">
            <div>
              <h3 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
                OUTLOOK_ADAPTER Settings
              </h3>
              <p className="mt-0.5 text-xs text-slate-500 dark:text-slate-400">
                Changes automatically update manifest.json and content.js.
              </p>
            </div>
            <button
              type="button"
              onClick={handleReset}
              className="inline-flex items-center gap-1 rounded-md border border-slate-200 px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-300 dark:hover:bg-slate-800 whitespace-nowrap"
            >
              <RotateCcw className="h-3.5 w-3.5" />
              <span>Reset</span>
            </button>
          </div>

          <div className="space-y-4">
            <label className="flex items-start gap-2.5 rounded-md border border-slate-200 bg-slate-50 p-3 text-xs dark:border-slate-800 dark:bg-slate-950">
              <input
                type="checkbox"
                checked={adapterConfig.includeCloudMicrosoft}
                onChange={(e) =>
                  onUpdateAdapterConfig({
                    ...adapterConfig,
                    includeCloudMicrosoft: e.target.checked,
                  })
                }
                className="mt-0.5 h-4 w-4 rounded border-slate-300 text-[#0f6cbd] focus:ring-[#0f6cbd]"
              />
              <span>
                <strong className="block font-semibold text-slate-900 dark:text-slate-100">
                  Include https://outlook.cloud.microsoft/*
                </strong>
                <span className="text-slate-500 dark:text-slate-400">
                  Enable if your Microsoft 365 organization redirects Outlook to the newer cloud.microsoft domain.
                </span>
              </span>
            </label>

            <div>
              <label
                htmlFor="adapter-listbox-selector"
                className="block text-xs font-semibold text-slate-700 dark:text-slate-300"
              >
                Dropdown container selector (listboxSelector)
              </label>
              <input
                id="adapter-listbox-selector"
                type="text"
                value={adapterConfig.listboxSelector}
                onChange={(e) =>
                  onUpdateAdapterConfig({
                    ...adapterConfig,
                    listboxSelector: e.target.value,
                  })
                }
                className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 font-mono text-xs text-slate-900 focus:border-[#0f6cbd] focus:outline-none dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              />
            </div>

            <div>
              <label
                htmlFor="adapter-item-selector"
                className="block text-xs font-semibold text-slate-700 dark:text-slate-300"
              >
                Suggestion row selector (suggestionItemSelector)
              </label>
              <input
                id="adapter-item-selector"
                type="text"
                value={adapterConfig.suggestionItemSelector}
                onChange={(e) =>
                  onUpdateAdapterConfig({
                    ...adapterConfig,
                    suggestionItemSelector: e.target.value,
                  })
                }
                className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 font-mono text-xs text-slate-900 focus:border-[#0f6cbd] focus:outline-none dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              />
            </div>

            <div>
              <label
                htmlFor="adapter-email-attrs"
                className="block text-xs font-semibold text-slate-700 dark:text-slate-300"
              >
                Email attribute candidates (comma-separated)
              </label>
              <input
                id="adapter-email-attrs"
                type="text"
                value={attrsDraft}
                onChange={(e) => setAttrsDraft(e.target.value)}
                onBlur={handleAttrsBlur}
                className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 font-mono text-xs text-slate-900 focus:border-[#0f6cbd] focus:outline-none dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              />
            </div>

            <div>
              <label
                htmlFor="adapter-recipient-regex"
                className="block text-xs font-semibold text-slate-700 dark:text-slate-300"
              >
                Recipient input keyword regex
              </label>
              <input
                id="adapter-recipient-regex"
                type="text"
                value={adapterConfig.recipientInputKeywords}
                onChange={(e) =>
                  onUpdateAdapterConfig({
                    ...adapterConfig,
                    recipientInputKeywords: e.target.value,
                  })
                }
                className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 font-mono text-xs text-slate-900 focus:border-[#0f6cbd] focus:outline-none dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
              />
            </div>
          </div>
        </section>

        {/* Right Column: Live Pasted HTML Extraction Tester */}
        <section
          aria-label="HTML suggestion extractor tester"
          className="flex flex-col gap-4 rounded-lg border border-slate-200 bg-white p-5 lg:col-span-7 dark:border-slate-800 dark:bg-slate-900"
        >
          <div>
            <h3 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
              Test Suggestion HTML Extraction
            </h3>
            <p className="mt-0.5 text-xs text-slate-500 dark:text-slate-400">
              Paste redacted outerHTML from an Outlook suggestion row (DevTools → Copy outerHTML) to verify whether the extension safely extracts a unique email.
            </p>
          </div>

          {/* Preset Selector Buttons */}
          <div className="flex flex-wrap gap-2">
            {HTML_INSPECTOR_PRESETS.map((preset) => (
              <button
                key={preset.id}
                type="button"
                onClick={() => setHtmlInput(preset.html)}
                className="rounded-md border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:border-[#0f6cbd] hover:text-[#0f6cbd] dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:border-[#479ef5] dark:hover:text-[#479ef5] whitespace-nowrap"
              >
                {preset.label}
              </button>
            ))}
          </div>

          <div>
            <label htmlFor="html-snippet-input" className="sr-only">
              Suggestion row outerHTML
            </label>
            <textarea
              id="html-snippet-input"
              rows={7}
              value={htmlInput}
              onChange={(e) => setHtmlInput(e.target.value)}
              spellCheck={false}
              className="w-full rounded-md border border-slate-300 bg-slate-950 p-3 font-mono text-xs leading-relaxed text-slate-100 focus:border-[#0f6cbd] focus:outline-none dark:border-slate-700"
            />
          </div>

          {/* Live Extraction Result */}
          <div
            data-testid="html-extraction-result"
            className={`rounded-md border p-4 ${
              inspection.status === 'extracted'
                ? 'border-emerald-200 bg-emerald-50/70 dark:border-emerald-900/60 dark:bg-emerald-950/30'
                : 'border-amber-200 bg-amber-50/70 dark:border-amber-900/60 dark:bg-amber-950/30'
            }`}
          >
            <div className="flex items-start gap-2.5">
              {inspection.status === 'extracted' ? (
                <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-700 dark:text-emerald-400" />
              ) : (
                <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-amber-700 dark:text-amber-400" />
              )}
              <div className="min-w-0 flex-1 space-y-1.5">
                <div className="flex flex-wrap items-center gap-2 text-xs font-semibold">
                  <span
                    className={
                      inspection.status === 'extracted'
                        ? 'text-emerald-800 dark:text-emerald-300'
                        : 'text-amber-800 dark:text-amber-300'
                    }
                  >
                    {inspection.status === 'extracted'
                      ? 'Email Reliably Extracted'
                      : inspection.status === 'ambiguous'
                        ? 'Skipped — Ambiguous Multiple Emails'
                        : 'Skipped — No Email Exposed in DOM'}
                  </span>
                  {inspection.email && (
                    <>
                      <span aria-hidden="true" className="text-slate-400">
                        ·
                      </span>
                      <code className="font-mono text-slate-900 dark:text-slate-100">
                        {inspection.email}
                      </code>
                    </>
                  )}
                </div>
                <p className="text-xs text-slate-700 dark:text-slate-300">
                  {inspection.reason}
                </p>

                {inspection.sources.length > 0 && (
                  <div className="pt-1 text-[11px] text-slate-600 dark:text-slate-400">
                    <span className="font-semibold">Matched in: </span>
                    {inspection.sources
                      .map((s) => `${s.source} (${s.email})`)
                      .join(' · ')}
                  </div>
                )}
              </div>
            </div>
          </div>
        </section>
      </div>
    </div>
  );
}
